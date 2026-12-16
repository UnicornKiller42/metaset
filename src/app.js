// metaset browser UI: open a file, show its metadata, edit it, save a new
// copy, then read the copy back and check the old values are gone.
// Everything happens on this device; there are no network requests.

import * as model from './ui-model.js';
import { presetsFor, resolvePreset, choicesFor, defaultChoices, presetById } from './presets.js';
import { checkGone } from './verify.js';
import { openFile, EncryptedPDFError, UnsupportedError, OfficeComingSoon } from './ui-formats.js';

const $ = (id) => document.getElementById(id);

function h(tag, attrs = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'text') el.textContent = v;
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (v === true) el.setAttribute(k, '');
    else el.setAttribute(k, v);
  }
  for (const c of children.flat()) if (c != null && c !== false) el.append(c);
  return el;
}

const KIND_NAMES = { pdf: 'PDF', docx: 'Word document', xlsx: 'Excel workbook', pptx: 'PowerPoint presentation' };
const ZONE = Intl.DateTimeFormat().resolvedOptions().timeZone;

let state = null;

// ---------------------------------------------------------------- opening

function showMessage(text, soft = false) {
  const m = $('message');
  m.textContent = text;
  m.classList.toggle('soft', soft);
  m.hidden = !text;
}

async function openBlob(file) {
  showMessage('');
  let bytes;
  try {
    bytes = new Uint8Array(await file.arrayBuffer());
  } catch {
    showMessage("metaset couldn't read that file from your device. Try choosing it again.");
    return;
  }
  let doc;
  try {
    doc = await openFile(file.name, bytes);
  } catch (err) {
    if (err instanceof OfficeComingSoon) showMessage('Office files are coming soon. For now metaset works with PDF files.', true);
    else if (err instanceof UnsupportedError && err.message === 'old-office') {
      showMessage('This is an older Office file (.doc, .xls or .ppt). metaset works with the newer kind. Open it in Word, Excel or PowerPoint and save it as .docx, .xlsx or .pptx first.');
    } else if (err instanceof UnsupportedError) showMessage("metaset works with PDF, Word (.docx), Excel (.xlsx) and PowerPoint (.pptx) files. This file isn't one of those.");
    else if (/OLE|password/i.test(err.message)) showMessage("This Office file is password-protected or very old, so metaset can't open it. Remove the password in the app, save it again, and open that copy.");
    else showMessage(`metaset couldn't read this file. It may be damaged or not what its name says. (${err.message})`);
    return;
  }
  state = {
    name: file.name,
    bytes,
    doc,
    kind: doc.kind,
    fields: model.fieldList(doc.kind, doc.values),
    presetId: '',
    choices: {},
    removeAll: false,
    saved: null,
  };
  state.initial = model.formFromValues(state.fields, doc.values);
  state.form = structuredClone(state.initial);
  render();
}

// ---------------------------------------------------------------- reading view

const fmtDate = new Intl.DateTimeFormat(undefined, {
  year: 'numeric', month: 'long', day: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit', timeZoneName: 'short',
});

// A stored date as the reader's local time, with what was actually stored.
function dateView(stored) {
  const f = model.isoToForm(stored);
  const ms = f.local ? model.instantOf(model.formToIso(f)) : null;
  if (ms == null) return [h('span', { text: stored })];
  const out = [h('span', { text: fmtDate.format(new Date(ms)) })];
  const m = /([+-]\d{2}:\d{2}|Z)$/.exec(stored);
  if (f.noZone) out.push(h('span', { class: 'sub-value', text: 'Stored without a time zone, so it is shown as your local time.' }));
  else if (m && m[1] !== f.offset && !(m[1] === 'Z' && f.offset === '+00:00')) {
    const wall = stored.replace('T', ' ').replace(/([+-]\d{2}:\d{2}|Z)$/, '');
    const zone = m[1] === 'Z' || m[1] === '+00:00' ? 'UTC' : `UTC${m[1]}`;
    out.push(h('span', { class: 'sub-value', text: `Stored as ${wall} ${zone}` }));
  }
  return out;
}

function metaCard(fields, values, { changed = new Set() } = {}) {
  const wrap = h('div');
  for (const g of model.GROUPS) {
    const inGroup = fields.filter((f) => f.group === g.id);
    // Other fields: only those the file has. Known fields: always, so "not set" is visible.
    const rows = inGroup.filter((f) => !f.custom || values[f.key] != null);
    const shown = g.id === 'other' ? rows.filter((f) => values[f.key] != null) : rows.filter((f) => !f.optional || values[f.key] != null);
    if (!shown.length) continue;
    const dl = h('dl', { class: 'rows' });
    for (const f of shown) {
      const v = values[f.key];
      const dd = h('dd');
      if (v == null || v === '') dd.append(h('span', { class: 'empty-value', text: 'Not set' }));
      else if (f.type === 'date') dd.append(...dateView(String(v)));
      else dd.append(String(v));
      if (changed.has(f.key)) dd.firstChild.after(h('span', { class: 'changed-mark', text: v == null ? 'removed' : 'changed' }));
      dl.append(h('div', { class: 'row' }, h('dt', {}, f.label, h('span', { class: 'tech', text: f.tech })), dd));
    }
    wrap.append(h('section', { class: 'group', 'aria-label': g.title }, h('h3', { text: g.title }), dl));
  }
  return wrap;
}

// Office files have many rarely used fields; show those only when set.
function markOptional(fields) {
  const common = new Set(['Author', 'Creator', 'Producer', 'CreationDate', 'ModDate', 'Title', 'Subject', 'Keywords',
    'creator', 'lastModifiedBy', 'Company', 'Application', 'AppVersion', 'created', 'modified', 'title', 'subject', 'keywords']);
  return fields.map((f) => ({ ...f, optional: !common.has(f.key) }));
}

function renderFlags() {
  const box = $('flags');
  box.replaceChildren();
  const { flags, notes } = state.doc;
  if (flags.encrypted) {
    box.append(h('div', { class: 'flag stop', role: 'note' },
      h('strong', { text: "This file is encrypted, so metaset can't change it." }),
      h('p', { text: 'It is protected with a password or with permissions. Remove the protection first, for example by printing it to a new PDF, then open that new file here.' })));
  }
  if (flags.signed) {
    box.append(h('div', { class: 'flag', role: 'note' },
      h('strong', { text: 'This file has a digital signature.' }),
      h('p', { text: 'Saving a new copy breaks the signature: the copy will no longer show as signed. Your original file keeps it.' })));
  }
  for (const n of notes) box.append(h('div', { class: 'flag info', role: 'note' }, h('p', { text: n })));
}

// ---------------------------------------------------------------- editing view

function inputId(key) {
  return `f-${key.replace(/[^A-Za-z0-9_-]/g, '_')}`;
}

function textField(f) {
  const id = inputId(f.key);
  const help = f.help ? h('p', { class: 'hint', id: `${id}-help`, text: f.help }) : null;
  const input = h('input', {
    type: 'text', id, autocomplete: 'off', spellcheck: 'false', 'aria-describedby': help ? `${id}-help` : null,
    oninput: (e) => { state.form[f.key] = e.target.value; update(); },
  });
  input.value = state.form[f.key] ?? '';
  const label = h('label', { for: id }, h('span', { class: 'plain', text: f.label }), h('span', { class: 'tech', text: f.tech }));
  const kids = [label, input, help];
  if (f.custom) {
    kids.push(h('div', { class: 'field-actions' },
      h('button', { type: 'button', class: 'link', text: `Remove “${f.label}”`, onclick: () => { state.form[f.key] = ''; input.value = ''; update(); } })));
  }
  return h('div', { class: 'field' }, ...kids);
}

function dateField(f) {
  const id = inputId(f.key);
  const d = state.form[f.key];
  const input = h('input', {
    type: 'datetime-local', id, step: '1', 'aria-describedby': `${id}-zone-label`,
    oninput: (e) => { state.form[f.key] = { ...state.form[f.key], local: e.target.value }; update(); },
  });
  input.value = d.local;
  const zone = h('select', {
    id: `${id}-zone`, 'aria-label': `${f.label}: time zone`,
    onchange: (e) => { state.form[f.key] = { ...state.form[f.key], offset: e.target.value }; update(); },
  }, model.OFFSETS.map((o) => h('option', { value: o.value, text: o.label })));
  zone.value = d.offset;
  const setValue = (v) => {
    state.form[f.key] = v;
    input.value = v.local;
    zone.value = v.offset;
    update();
  };
  return h('fieldset', { class: 'field', 'data-key': f.key },
    h('legend', {}, h('label', { for: id }, h('span', { class: 'plain', text: f.label }), h('span', { class: 'tech', text: f.tech }))),
    h('div', { class: 'date-row' }, input, zone),
    h('p', { class: 'visually-hidden', id: `${id}-zone-label`, text: 'Date and time, followed by its time zone.' }),
    h('div', { class: 'field-actions' },
      h('button', { type: 'button', class: 'link', text: 'Now', onclick: () => setValue(model.formFromDate(new Date())) }),
      h('button', { type: 'button', class: 'link', text: 'Clear', onclick: () => setValue({ local: '', offset: state.form[f.key].offset }) })));
}

function renderFields() {
  const box = $('fields');
  box.replaceChildren(h('p', { class: 'hint', text: `Times are shown in your time zone (${ZONE}). You can pick another zone for each date.` }));
  for (const g of model.GROUPS) {
    const inGroup = state.fields.filter((f) => f.group === g.id && (!f.optional || state.initial[f.key] || state.form[f.key]));
    if (!inGroup.length) continue;
    box.append(h('section', { class: 'group', 'aria-label': g.title }, h('h3', { text: g.title }),
      inGroup.map((f) => (f.type === 'date' ? dateField(f) : textField(f)))));
  }
  setDisabled(box, state.removeAll || state.doc.flags.encrypted);
}

function setDisabled(box, off) {
  box.classList.toggle('off', off);
  for (const el of box.querySelectorAll('input, select, button')) el.disabled = off;
}

function renderPreset() {
  const sel = $('preset-select');
  const list = presetsFor(state.kind);
  sel.replaceChildren(h('option', { value: '', text: 'Keep the app details as they are' }),
    ...list.map((p) => h('option', { value: p.id, text: p.label })));
  sel.value = state.presetId;
  const opts = $('preset-options');
  opts.replaceChildren();
  $('preset-match').hidden = true;
  const preset = presetById(state.presetId);
  $('preset-note').textContent = state.kind === 'pdf'
    ? 'This fills in the app details with the exact words that app writes.'
    : 'This fills in the app name and version with the exact words that app writes.';
  if (!preset) return;
  for (const o of preset.options) {
    const id = `opt-${o.id}`;
    const s = h('select', { id, onchange: (e) => { state.choices[o.id] = e.target.value; applyPreset(); } },
      choicesFor(o, state.kind).map((c) => h('option', { value: c.value, text: c.label })));
    s.value = state.choices[o.id];
    opts.append(h('div', { class: 'field' }, h('label', { for: id }, h('span', { class: 'plain', text: o.label })), s));
  }
  const r = resolvePreset(state.presetId, state.choices, state.kind);
  $('preset-note').textContent = r.notes.join(' ');
  const match = model.presetMatchLine(r);
  $('preset-match').textContent = match ?? '';
  $('preset-match').hidden = !match;
}

function applyPreset() {
  const r = resolvePreset(state.presetId, state.choices, state.kind);
  if (!r) return;
  if (state.kind === 'pdf') {
    // The app's strings, and both dates in the zone the app writes (UTC for
    // the Mac and Chrome), shown converted so the form says what the file will say.
    state.form = model.formWithPreset(state.fields, state.form, r);
  } else if (r.office) {
    for (const [k, v] of Object.entries(r.office)) state.form[k] = v;
  }
  renderPreset();
  renderFields();
  update();
}

function runAction(a) {
  if (a.type === 'clear') {
    const cur = state.form[a.key];
    state.form[a.key] = cur && typeof cur === 'object' ? { local: '', offset: cur.offset } : '';
  } else if (a.type === 'zone') state.form[a.key] = model.reZone(state.form[a.key], a.value);
  else if (a.type === 'copy') state.form[a.key] = { ...state.form[a.from] };
  else if (a.type === 'add') {
    state.form[a.key] = a.value;
    if (!state.fields.some((f) => f.key === a.key)) state.fields.push({ key: a.key, tech: a.key, label: a.key, group: 'other', custom: true });
  }
  renderFields();
  update();
}

function renderWarnings() {
  const box = $('warnings');
  const preset = state.presetId ? resolvePreset(state.presetId, state.choices, state.kind) : null;
  const list = model.checkForm(state.fields, state.form, { preset, kind: state.kind, removeAll: state.removeAll });
  box.replaceChildren();
  if (!list.length) return;
  box.append(h('h3', { class: 'visually-hidden', text: 'Things to check' }));
  for (const w of list) {
    box.append(h('div', { class: 'warning' }, h('p', { text: w.text }),
      w.action ? h('button', { type: 'button', class: 'link', text: w.action.label, onclick: () => runAction(w.action) }) : null));
  }
}

// Called after every edit.
function update() {
  renderWarnings();
}

// ---------------------------------------------------------------- saving

function download(bytes, name) {
  const type = state.kind === 'pdf' ? 'application/pdf' : 'application/octet-stream';
  const url = URL.createObjectURL(new Blob([bytes], { type }));
  const a = h('a', { href: url, download: name });
  document.body.append(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 60000);
}

function save(e) {
  e.preventDefault();
  if (state.doc.flags.encrypted) return;
  const preset = state.presetId ? resolvePreset(state.presetId, state.choices, state.kind) : null;
  const changes = model.changesForSave(state.fields, state.initial, state.form, { removeAll: state.removeAll, preset });
  let out;
  try {
    out = state.doc.write(changes);
  } catch (err) {
    showResultError(`metaset couldn't write the new copy. (${err.message})`);
    return;
  }
  const name = $('out-name').value.trim() || state.name;
  state.saved = { bytes: out, name };
  download(out, name);
  showResult(changes, out);
}

// A Mac (not an iPad, which also says Macintosh).
function isMac() {
  const p = navigator.userAgentData?.platform;
  if (p) return p === 'macOS';
  return /Macintosh/.test(navigator.userAgent) && !(navigator.maxTouchPoints > 1);
}

function showResultError(text) {
  const box = $('result');
  box.hidden = false;
  $('result-sub').textContent = text;
  $('after-card').replaceChildren();
  $('verify').replaceChildren();
  $('verify').className = 'verify found';
  $('download-again').hidden = true;
  $('mac-note').hidden = true;
  box.focus();
}

function showResult(changes, out) {
  const box = $('result');
  box.hidden = false;
  $('download-again').hidden = false;
  let after;
  try {
    after = state.doc.reread(out);
  } catch (err) {
    showResultError(`The new copy was saved, but metaset couldn't read it back. (${err.message})`);
    return;
  }
  const fields = markOptional(model.fieldList(state.kind, after.values));
  const changed = new Set();
  for (const f of state.fields) {
    const was = state.doc.values[f.key];
    const now = after.values[f.key];
    if ((was ?? null) !== (now ?? null)) changed.add(f.key);
  }
  const allFields = [...fields, ...state.fields.filter((f) => !fields.some((x) => x.key === f.key) && changed.has(f.key))];
  const nChanged = changed.size;
  const summary = changes.removeAll ? 'All metadata was removed.'
    : nChanged === 0 ? 'No details changed.'
      : nChanged === 1 ? 'One detail changed.' : `${nChanged} details changed.`;
  $('result-sub').textContent = `Saved as “${state.saved.name}” to your downloads. ${summary}`;
  $('after-card').replaceChildren(metaCard(allFields, after.values, { changed }));
  $('mac-note').hidden = !isMac();

  const v = $('verify');
  v.className = 'verify busy';
  v.replaceChildren(h('p', { text: 'Looking for the old values in the saved file…' }));
  box.focus();
  // Let the page paint first: searching a large file takes a moment.
  setTimeout(() => verify(out, after), 30);
}

function verify(out, after) {
  const v = $('verify');
  const items = model.oldValuesToCheck(state.fields, state.doc.raw, after.values, state.doc.extra);
  if (!items.length) {
    v.className = 'verify';
    v.replaceChildren(h('p', { text: 'There were no old values to look for.' }));
    return;
  }
  const terms = [...new Set(items.flatMap((i) => i.terms))];
  const results = new Map(checkGone(out, terms).map((r) => [r.value, r.found.length > 0]));
  const found = items.filter((i) => i.terms.some((t) => results.get(t)));
  if (!found.length) {
    v.className = 'verify';
    v.replaceChildren(h('p', {
      text: `None of the old values were found anywhere in the saved file, including inside its compressed parts. metaset looked for ${items.length === 1 ? 'one old value' : `${items.length} old values`}.`,
    }));
    return;
  }
  v.className = 'verify found';
  v.replaceChildren(
    h('p', { text: found.length === 1 ? 'One old value is still somewhere in the saved file:' : `${found.length} old values are still somewhere in the saved file:` }),
    h('ul', {}, found.map((i) => h('li', { text: `${i.label}: “${i.shown}”` }))),
    h('p', { text: 'metaset only changes the metadata. If the same words appear in the document itself, for example your name in the letter, they stay there. The other old values were not found.' }),
  );
}

// ---------------------------------------------------------------- render

function render() {
  $('intro').hidden = true;
  $('file').hidden = false;
  $('result').hidden = true;
  $('file-name').textContent = state.name;
  const facts = [KIND_NAMES[state.kind] ?? 'File'];
  if (state.doc.facts.pages) facts.push(state.doc.facts.pages === 1 ? '1 page' : `${state.doc.facts.pages} pages`);
  facts.push(state.bytes.length < 1e6 ? `${Math.max(1, Math.round(state.bytes.length / 1024))} KB` : `${(state.bytes.length / 1e6).toFixed(1)} MB`);
  $('file-facts').textContent = facts.join(' · ');
  renderFlags();

  state.fields = markOptional(state.fields);
  const values = state.doc.values;
  const any = Object.keys(values).length > 0;
  $('now-sub').textContent = state.doc.flags.encrypted
    ? "metaset can't read the details of an encrypted file."
    : any ? 'Anyone who opens the file can see these, for example under File › Properties.' : 'This file carries no metadata at all.';
  $('now-card').replaceChildren(state.doc.flags.encrypted ? '' : metaCard(state.fields, values));

  const form = $('edit-form');
  form.hidden = !!state.doc.flags.encrypted;
  $('remove-all').checked = false;
  $('out-name').value = state.name;
  renderPreset();
  renderFields();
  update();
  $('file-name').setAttribute('tabindex', '-1');
  $('file-name').focus();
}

function reset() {
  state = null;
  $('file').hidden = true;
  $('intro').hidden = false;
  showMessage('');
  $('file-input').value = '';
  $('dropzone').focus();
}

// ---------------------------------------------------------------- wiring

function pick() {
  $('file-input').click();
}

function init() {
  $('dropzone').addEventListener('click', pick);
  $('open-another').addEventListener('click', () => { reset(); pick(); });
  $('file-input').addEventListener('change', (e) => {
    const f = e.target.files?.[0];
    if (f) openBlob(f);
  });
  $('preset-select').addEventListener('change', (e) => {
    state.presetId = e.target.value;
    const p = presetById(state.presetId);
    state.choices = p ? defaultChoices(p, state.kind) : {};
    if (p) applyPreset();
    else { renderPreset(); update(); }
  });
  $('remove-all').addEventListener('change', (e) => {
    state.removeAll = e.target.checked;
    setDisabled($('fields'), state.removeAll);
    setDisabled($('preset'), state.removeAll);
    update();
  });
  $('edit-form').addEventListener('submit', save);
  $('download-again').addEventListener('click', () => state?.saved && download(state.saved.bytes, state.saved.name));

  // Drop anywhere on the page.
  let depth = 0;
  const hasFiles = (e) => [...(e.dataTransfer?.types ?? [])].includes('Files');
  window.addEventListener('dragenter', (e) => { if (hasFiles(e)) { depth++; document.body.classList.add('dragging'); } });
  window.addEventListener('dragleave', () => { if (--depth <= 0) { depth = 0; document.body.classList.remove('dragging'); } });
  window.addEventListener('dragover', (e) => { if (hasFiles(e)) e.preventDefault(); });
  window.addEventListener('drop', (e) => {
    if (!hasFiles(e)) return;
    e.preventDefault();
    depth = 0;
    document.body.classList.remove('dragging');
    const f = e.dataTransfer.files?.[0];
    if (f) openBlob(f);
  });

  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    navigator.serviceWorker.register('sw.js').catch(() => {});
  }
}

init();
