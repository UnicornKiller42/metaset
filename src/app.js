// metaset browser UI: open a file, show its metadata, edit it, save a new
// copy, then read the copy back and check the old values are gone.
// Everything happens on this device; there are no network requests.

import * as model from './ui-model.js';
import { presetsFor, presetLabel, resolvePreset, choicesFor, defaultChoices, presetById } from './presets.js';
import { checkGone } from './verify.js';
import { openFile, openErrorText, saveErrorText, rereadErrorText, searchErrorText, saveName, hiddenGone, olderNote, olderNoteParts, fixHintParts, whereStill, OfficeComingSoon } from './ui-formats.js';

const $ = (id) => document.getElementById(id);

function h(tag, attrs = {}, ...children) {
  const el = document.createElement(tag);
  for (const [k, v] of Object.entries(attrs)) {
    if (v == null || v === false) continue;
    if (k === 'class') el.className = v;
    else if (k === 'text') el.textContent = model.showControls(v);
    else if (k.startsWith('on')) el.addEventListener(k.slice(2), v);
    else if (v === true) el.setAttribute(k, '');
    else el.setAttribute(k, v);
  }
  for (const c of children.flat()) if (c != null && c !== false) el.append(typeof c === 'string' ? model.showControls(c) : c);
  return el;
}

const KIND_NAMES = {
  pdf: 'PDF', docx: 'Word document', xlsx: 'Excel workbook', pptx: 'PowerPoint presentation',
  odt: 'OpenDocument text', ods: 'OpenDocument spreadsheet', odp: 'OpenDocument presentation', odg: 'OpenDocument drawing',
};
const ZONE = Intl.DateTimeFormat().resolvedOptions().timeZone;

let state = null;
// Each open (a file or a sample) takes the next number before it waits on
// anything. A file that finishes reading after a newer one was opened, or
// after the page went back to the start, is dropped, so a big file read
// slowly can't replace the small one you opened after it.
let opening = 0;

// ---------------------------------------------------------------- opening

// The region stays on the page, empty when there is nothing to say: a
// screen reader reads out an alert whose text changes, not a hidden one shown.
// text: a string, or a list of strings and elements (a file name in a bdi).
function showMessage(text, soft = false) {
  const m = $('message');
  if (Array.isArray(text)) m.replaceChildren(...text.map((c) => (typeof c === 'string' ? model.showControls(c) : c)));
  else m.textContent = model.showControls(text);
  m.classList.toggle('soft', soft);
}

async function openBlob(file, run = ++opening) {
  showMessage('');
  let bytes;
  try {
    bytes = new Uint8Array(await file.arrayBuffer());
  } catch {
    if (run === opening) showMessage("metaset couldn't read that file from your device. Try choosing it again.");
    return false;
  }
  if (run !== opening) return false;
  let doc;
  try {
    doc = await openFile(file.name, bytes);
  } catch (err) {
    if (run === opening) showMessage(openErrorText(err, bytes.length), err instanceof OfficeComingSoon);
    return false;
  }
  if (run !== opening) return false;
  state = {
    name: file.name,
    bytes,
    doc,
    kind: doc.kind,
    fields: model.fieldList(doc.kind, doc.values),
    presetId: '',
    choices: {},
    applied: null, // the resolved preset last filled into the form
    removeAll: false,
    fixes: {}, // the ticked fixes under the notes: { [id]: { on, name } }
    saved: null,
  };
  state.initial = model.formFromValues(state.fields, doc.values);
  state.form = structuredClone(state.initial);
  render();
  return true;
}

// metaset opens one file at a time. When several are dropped together, it
// opens the first and says so, instead of leaving the others out silently.
async function openDropped(files) {
  const f = files[0];
  if (!f) return false;
  const opened = await openBlob(f);
  const rest = files.length - 1;
  if (opened && rest > 0) {
    showMessage(['metaset opens one file at a time, so it opened “', h('bdi', { text: f.name }), `” and not the other ${rest === 1 ? 'one' : rest}. Drop or choose each of them on its own when you are done with this one.`], true);
  }
  return opened;
}

// ---------------------------------------------------------------- reading view

const fmtDate = new Intl.DateTimeFormat(undefined, {
  year: 'numeric', month: 'short', day: 'numeric', hour: '2-digit', minute: '2-digit', second: '2-digit', timeZoneName: 'short',
});

const reduceMotion = () => window.matchMedia('(prefers-reduced-motion: reduce)').matches;
const EASE_OUT = 'cubic-bezier(0.23, 1, 0.32, 1)';

// A stored date as the reader's local time, with what was actually stored.
function dateView(stored) {
  const f = model.isoToForm(stored);
  const ms = f.local ? model.instantOf(model.formToIso(f)) : null;
  if (ms == null) return [h('span', { text: stored })];
  const out = [h('span', { class: 'num', text: fmtDate.format(new Date(ms)) })];
  const m = /([+-]\d{2}:\d{2}|Z)$/.exec(stored);
  if (f.noZone) out.push(h('span', { class: 'sub', text: 'Stored without a time zone, so it is shown as your local time.' }));
  else if (m && m[1] !== f.offset && !(m[1] === 'Z' && f.offset === '+00:00')) {
    const wall = stored.replace('T', ' ').replace(/([+-]\d{2}:\d{2}|Z)$/, '');
    const zone = m[1] === 'Z' || m[1] === '+00:00' ? 'UTC' : `UTC${m[1]}`;
    out.push(h('span', { class: 'sub', text: `Stored as ${wall} ${zone}` }));
  }
  return out;
}

// One stored value as the sheets show it: the text, a date with its
// "stored as" line, or "Not set". The text takes its direction from itself,
// so a Hebrew or Arabic value reads right to left and keeps its order.
function valueView(f, v) {
  if (v == null || v === '') return [h('span', { class: 'empty', text: 'Not set' })];
  if (f.type === 'date') return dateView(String(v));
  return [h('span', { dir: 'auto', text: String(v) })];
}

// Which rows a sheet shows. Known fields always, so "Not set" is visible;
// other (custom) fields and Office's rarely used ones only when set, in the
// file (values) or in the new copy (form, when given).
function shownFields(fields, values, form = null) {
  const set = (f) => (values[f.key] != null && values[f.key] !== '') || (form && model.isFilled(form[f.key]));
  return fields.filter((f) => (!f.custom && !f.optional && f.group !== 'other') || set(f));
}

// The read-back sheet: what someone who opens the saved copy sees, the
// changed values on the highlighter.
function metaCard(fields, values, { changed = new Set() } = {}) {
  const wrap = h('div');
  const shown = shownFields(fields, values).concat(fields.filter((f) => changed.has(f.key) && !shownFields(fields, values).includes(f)));
  for (const g of model.GROUPS) {
    const rows = shown.filter((f) => f.group === g.id);
    if (!rows.length) continue;
    const dl = h('dl');
    for (const f of rows) {
      const v = values[f.key];
      const dd = h('dd');
      const view = valueView(f, v);
      if (changed.has(f.key)) {
        dd.append(h('mark', {}, view[0]), ...view.slice(1), h('span', { class: 'changed-mark', text: v == null || v === '' ? 'removed' : 'changed' }));
      } else dd.append(...view);
      dl.append(h('div', { class: changed.has(f.key) ? 'rb changed' : 'rb' }, h('dt', {}, f.label, h('code', { text: f.tech })), dd));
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

// Text and { value } parts as a list of text and elements, each value in its
// own bdi, so a right-to-left name keeps the punctuation around it in place.
function withBdi(parts) {
  return parts.map((x) => (typeof x === 'string' ? x : h('bdi', { text: x.value })));
}

// A note on what the file holds, with each name or path it quotes in its
// own bdi, so two right-to-left names in a row keep their order.
function noteText(n) {
  return h('p', {}, withBdi(n.parts ?? [n.text]));
}

// The earlier-version note with its old values marked as still in the file.
// The marks come from the list of values, so a value with a quote mark in it
// is marked whole. The mark shows where each value starts and ends, so its
// quotes are hidden from sight; a screen reader, which reads the text and not
// the mark, still gets them and hears each value apart.
function noteWithOldValues(older) {
  const p = h('p');
  for (const part of olderNoteParts(older)) {
    if (typeof part !== 'string') p.append(h('span', { class: 'old', dir: 'auto', text: part.old }));
    else if (part === '“' || part === '”') p.append(h('span', { class: 'visually-hidden', text: part }));
    else p.append(model.showControls(part));
  }
  return p;
}

function renderFlags() {
  const box = $('flags');
  box.replaceChildren();
  const { flags, notes } = state.doc;
  const older = state.doc.older?.length ? olderNote(state.doc.older) : null;
  if (flags.encrypted) {
    box.append(h('div', { class: 'finding leak', role: 'note' },
      h('p', { text: 'It is protected with a password or with permissions. Remove the protection first, for example by printing it to a new PDF, then open that new file here.' })));
  }
  if (flags.signed) {
    box.append(h('div', { class: 'finding', role: 'note' },
      h('p', { class: 'finding-title', text: 'This file has a digital signature.' }),
      h('p', { text: 'Saving a new copy breaks the signature, so the copy leaves it out, with the signer’s name, place, reason, contact details, signing time and certificate. The signature field stays, unsigned, and so does what it shows on the page, which can include the signer’s name. Your original file keeps the signature.' })));
  }
  const hidden = state.doc.hidden ?? [];
  for (const n of notes) {
    if (hidden.some((x) => x.text === n)) continue;
    if (n === older) {
      box.append(h('div', { class: 'finding leak', role: 'note' },
        h('p', { class: 'finding-title', text: 'An earlier version is still inside' }), noteWithOldValues(state.doc.older)));
    } else box.append(h('div', { class: 'finding', role: 'note' }, h('p', { text: n })));
  }
  for (const n of hidden) {
    box.append(h('div', { class: 'finding', role: 'note' }, noteText(n), n.fix && !flags.encrypted ? fixControl(n.fix) : null));
  }
  $('verdict').classList.toggle('many', box.childElementCount > 3);
  $('verdict').classList.toggle('alone', box.childElementCount === 0);
}

// A checkbox under a note, off until ticked, with a name box for the fixes
// that put another name on comments or tracked changes.
function fixControl(fix) {
  const id = `fix-${fix.id}`;
  const st = (state.fixes[fix.id] ??= { on: false, name: '' });
  const nameRow = fix.name
    ? h('div', { class: 'fix-name', hidden: !st.on },
      h('label', { for: `${id}-name`, text: 'Name to put on them' }),
      h('input', {
        type: 'text', id: `${id}-name`, value: st.name, autocomplete: 'off', spellcheck: 'false', placeholder: 'Same as the author',
        'aria-describedby': fix.hint ? `${id}-hint` : null,
        oninput: (e) => { st.name = e.target.value; },
      }))
    : null;
  return h('div', { class: 'fix' },
    h('label', { class: 'check', for: id },
      h('input', {
        type: 'checkbox', id, checked: st.on,
        onchange: (e) => {
          st.on = e.target.checked;
          if (nameRow) nameRow.hidden = !st.on;
        },
      }),
      h('span', { text: fix.label })),
    fix.hint ? h('p', { class: 'hint', id: `${id}-hint`, text: fix.hint }) : null,
    nameRow);
}

// ---------------------------------------------------------------- editing view

// Each character other than a letter or digit as its code, so two keys
// never share an id (名前 and שם, p q and p_q), and no key's id ends in the
// "-help" or "-zone" of another's.
function inputId(key) {
  return `f-${key.replace(/[^A-Za-z0-9]/g, (c) => `_${c.charCodeAt(0).toString(16)}_`)}`;
}

function textInput(f) {
  const id = inputId(f.key);
  const input = h('input', {
    type: 'text', id, dir: 'auto', autocomplete: 'off', spellcheck: 'false', placeholder: 'Not set',
    'aria-describedby': f.help ? `${id}-help` : null,
    oninput: (e) => { state.form[f.key] = e.target.value; update(); },
  });
  input.value = state.form[f.key] ?? '';
  const kids = [input];
  if (f.custom) {
    kids.push(h('span', { class: 'field-actions' },
      h('button', { type: 'button', class: 'link', text: `Remove “${f.label}”`, onclick: () => { state.form[f.key] = ''; input.value = ''; update(); } })));
  }
  return kids;
}

function dateInput(f) {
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
  return [
    h('div', { class: 'date' }, input, zone),
    h('span', { class: 'visually-hidden', id: `${id}-zone-label`, text: 'Date and time, followed by its time zone.' }),
    h('span', { class: 'field-actions' },
      h('button', { type: 'button', class: 'link', text: 'Now', 'aria-label': `${f.label}: now`, onclick: () => setValue(model.formFromDate(new Date())) }),
      h('button', { type: 'button', class: 'link', text: 'Clear', 'aria-label': `${f.label}: clear`, onclick: () => setValue({ local: '', offset: state.form[f.key].offset }) })),
  ];
}

// One sheet for both: each row has the label, what the file says now and
// the box for the new copy. Office's optional fields show when set in
// either column.
function renderFields() {
  const box = $('fields');
  box.replaceChildren();
  const values = state.doc.values;
  const shown = shownFields(state.fields, values, state.form);
  const zoneNote = state.presetId ? resolvePreset(state.presetId, state.choices, state.kind)?.dates : null;
  for (const g of model.GROUPS) {
    const rows = shown.filter((f) => f.group === g.id);
    if (!rows.length) continue;
    const group = h('section', { class: 'group', 'aria-label': g.title }, h('h3', { text: g.title }));
    for (const f of rows) {
      const id = inputId(f.key);
      group.append(h('div', { class: 'row', 'data-key': f.key },
        h('label', { class: 'key', for: id }, h('span', { text: f.label }), h('code', { text: f.tech })),
        h('div', { class: 'now' }, ...valueView(f, values[f.key])),
        h('div', { class: 'new' }, ...(f.type === 'date' ? dateInput(f) : textInput(f)),
          h('span', { class: 'mark-changed', 'aria-hidden': 'true', text: 'changed' })),
        f.help ? h('p', { class: 'visually-hidden', id: `${id}-help`, text: f.help }) : null));
    }
    if (g.id === 'when') {
      const utc = zoneNote === 'utc-z' || zoneNote === 'utc-offset';
      group.append(h('p', { class: 'zone-hint', text: `Times are shown in your time zone (${ZONE}).${utc ? ' This app writes them in UTC.' : ' You can pick another zone for each date.'}` }));
    }
    box.append(group);
  }
  setDisabled(box, state.removeAll || state.doc.flags.encrypted);
  $('sheet').classList.toggle('off', state.removeAll);
}

function setDisabled(box, off) {
  box.classList.toggle('off', off);
  for (const el of box.querySelectorAll('input, select, button')) el.disabled = off;
}

const KEEP_LABEL = 'Keep the app details as they are';

// The preset picker: one tile per preset this kind of file can take, from
// presetsFor(kind). "Remove everything" is the tile after them, the real
// #remove-all checkbox in index.html.
function renderTiles() {
  const box = $('preset-tiles');
  const list = [{ id: '', label: KEEP_LABEL, tile: { sym: '=', name: 'Keep as it is', os: null } },
    ...presetsFor(state.kind).map((p) => {
      const label = presetLabel(p, state.kind);
      return { id: p.id, label, tile: model.presetTile(p.id, state.kind, label) };
    })];
  const tiles = list.map((p) => {
    const on = p.id === state.presetId;
    return h('button', {
      type: 'button', role: 'radio', class: p.id ? 'tile' : 'tile keep', 'aria-checked': String(on), tabindex: on ? '0' : '-1',
      // The spoken name starts with the words on the tile, so voice control finds it.
      'aria-label': p.label.toLowerCase().includes(p.tile.name.toLowerCase()) ? p.label : `${p.tile.name}: ${p.label}`,
      'data-id': p.id, onclick: () => choosePreset(p.id),
    }, h('span', { class: 'sym', 'aria-hidden': 'true', text: p.tile.sym }), h('span', { class: 'name', text: p.tile.name }),
    p.tile.os ? h('span', { class: 'os', text: p.tile.os }) : null);
  });
  box.replaceChildren(...tiles);
  for (const t of tiles) t.disabled = state.removeAll;
}

// Arrow keys move between the preset tiles, as in any radio group.
function onTileKey(e) {
  const keys = { ArrowRight: 1, ArrowDown: 1, ArrowLeft: -1, ArrowUp: -1, Home: -Infinity, End: Infinity };
  if (!(e.key in keys) || !e.target.matches('.tile[role=radio]')) return;
  e.preventDefault();
  const all = [...$('preset-tiles').querySelectorAll('.tile[role=radio]')];
  const i = all.indexOf(e.target);
  const step = keys[e.key];
  const next = step === -Infinity ? 0 : step === Infinity ? all.length - 1 : (i + step + all.length) % all.length;
  choosePreset(all[next].dataset.id);
  $('preset-tiles').querySelector(`.tile[data-id="${CSS.escape(all[next].dataset.id)}"]`)?.focus();
}

function choosePreset(id) {
  if (state.removeAll) return;
  state.presetId = id;
  const p = presetById(id);
  state.choices = p ? defaultChoices(p, state.kind) : {};
  if (p) applyPreset();
  else {
    // "Keep as it is": what the last app filled in goes back to the file's values.
    state.form = model.formWithoutPreset(state.fields, state.form, state.applied, state.initial);
    state.applied = null;
    renderPreset(); renderFields(); update();
  }
}

// The tiles and option boxes are built again on every pick, so the
// keyboard focus goes back to the same tile or box afterwards.
function renderPreset() {
  const a = document.activeElement;
  const sel = a && $('preset').contains(a)
    ? (a.dataset.id != null ? `.tile[data-id="${CSS.escape(a.dataset.id)}"]` : a.id ? `#${CSS.escape(a.id)}` : null)
    : null;
  drawPreset();
  if (sel && !$('preset').contains(document.activeElement)) $('preset').querySelector(sel)?.focus();
}

function drawPreset() {
  renderTiles();
  const opts = $('preset-options');
  opts.replaceChildren();
  $('preset-match').hidden = true;
  const preset = presetById(state.presetId);
  const note = $('preset-note');
  if (!preset) {
    note.textContent = state.kind === 'pdf'
      ? 'Pick an app to fill in the app details with the exact words it writes.'
      : 'Pick an app to fill in the app name and version with the exact words it writes.';
    return;
  }
  for (const o of preset.options) {
    const id = `opt-${o.id}`;
    const s = h('select', { id, onchange: (e) => { state.choices[o.id] = e.target.value; applyPreset(); } },
      choicesFor(o, state.kind).map((c) => h('option', { value: c.value, text: c.label })));
    s.value = state.choices[o.id];
    opts.append(h('div', { class: 'inline-field' }, h('label', { for: id, text: o.label }), s));
  }
  const r = resolvePreset(state.presetId, state.choices, state.kind);
  note.replaceChildren(h('strong', { text: `${presetLabel(preset, state.kind)}.` }), model.showControls(` ${r.notes.join(' ')}`));
  const match = model.presetMatchLine(r);
  $('preset-match').replaceChildren(h('span', { class: 'tick', 'aria-hidden': 'true' }), h('span', { text: match ?? '' }));
  $('preset-match').hidden = !match;
}

function applyPreset() {
  const r = resolvePreset(state.presetId, state.choices, state.kind);
  if (!r) return;
  const before = model.changedKeys(state.fields, state.initial, state.form);
  // The app's strings, and both dates as the app writes them (UTC for the
  // Mac, Chrome and Office files; Word's Office dates without seconds),
  // shown converted so the form says what the file will say.
  state.form = model.formWithPreset(state.fields, state.form, r, undefined, { previous: state.applied, initial: state.initial });
  state.applied = r;
  renderPreset();
  renderFields();
  update();
  growMarks(before);
}

// Motion 1: the highlighter grows on each row the preset just changed.
function growMarks(before) {
  if (reduceMotion()) return;
  let i = 0;
  for (const row of $('fields').querySelectorAll('.row.changed')) {
    if (before.has(row.dataset.key)) continue;
    row.querySelector('.new').animate(
      [{ transform: 'scaleY(0.3)', opacity: 0 }, { transform: 'none', opacity: 1 }],
      { duration: 220, delay: 40 * i++, easing: EASE_OUT, fill: 'backwards', pseudoElement: '::before' },
    );
  }
}

function runAction(a) {
  if (a.type === 'clear') {
    const cur = state.form[a.key];
    state.form[a.key] = cur && typeof cur === 'object' ? { local: '', offset: cur.offset } : '';
  } else if (a.type === 'zone') state.form[a.key] = model.reZone(state.form[a.key], a.value);
  else if (a.type === 'copy') state.form[a.key] = { ...state.form[a.from] };
  else if (a.type === 'set') state.form[a.key] = a.value;
  else if (a.type === 'add') {
    state.form[a.key] = a.value;
    if (!state.fields.some((f) => f.key === a.key)) state.fields.push({ key: a.key, tech: a.key, label: a.key, group: 'other', custom: true });
  }
  renderFields();
  update();
  // Keep the keyboard where the fix was: on the field it changed.
  $(inputId(a.key))?.focus({ preventScroll: true });
}

// Each warning shows under the row it is about (or under the preset
// picker); one hidden live region reads them out when the list changes.
// The field names a warning quotes are each in a bdi.
let spoken = '';
function renderWarnings() {
  const preset = state.presetId ? resolvePreset(state.presetId, state.choices, state.kind) : null;
  const list = model.checkForm(state.fields, state.form, { preset, kind: state.kind, removeAll: state.removeAll });
  for (const el of document.querySelectorAll('#fields .warning, #preset-warnings .warning')) el.remove();
  for (const w of list) {
    const el = h('div', { class: 'warning', role: 'note' }, h('p', {}, withBdi(w.parts ?? [w.text])),
      w.action ? h('button', { type: 'button', class: 'btn btn-fix', text: w.action.label, onclick: () => runAction(w.action) }) : null);
    const row = w.key && $('fields').querySelector(`.row[data-key="${CSS.escape(w.key)}"]`);
    (row || $('preset-warnings')).append(el);
  }
  const text = list.map((w) => w.text).join('\n');
  if (text !== spoken) {
    spoken = text;
    $('warnings').replaceChildren(...list.map((w) => h('p', {}, withBdi(w.parts ?? [w.text]))));
  }
}

// The rows that differ from the file, and the count on the save bar.
function renderChanged() {
  const changed = model.changedKeys(state.fields, state.initial, state.form);
  for (const row of $('fields').querySelectorAll('.row')) row.classList.toggle('changed', changed.has(row.dataset.key));
  const count = $('save-count');
  count.textContent = model.changeCountText(changed.size, state.removeAll);
  count.classList.toggle('none', !changed.size && !state.removeAll);
}

// Called after every edit.
function update() {
  renderChanged();
  renderWarnings();
  renderFixHints();
}

// The author the new copy will name, as the name fixes fall back to it.
function authorAfter() {
  if (state.removeAll) return '';
  return String(state.form[state.kind === 'pdf' ? 'Author' : 'creator'] ?? '').trim();
}

// The hints under the name boxes say which name an empty box gives, with
// the author's name in a bdi.
function renderFixHints() {
  const author = authorAfter();
  for (const n of state.doc.hidden ?? []) {
    if (!n.fix?.name) continue;
    const id = `fix-${n.fix.id}`;
    const hint = $(`${id}-hint`);
    if (hint) hint.replaceChildren(...withBdi(fixHintParts(n.fix, state.kind, author)).map((c) => (typeof c === 'string' ? model.showControls(c) : c)));
    const input = $(`${id}-name`);
    if (input) input.placeholder = author || (state.kind === 'pdf' ? 'No name' : 'Author');
  }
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
  changes.fixes = Object.fromEntries(Object.entries(state.fixes).filter(([, f]) => f.on));
  let out;
  try {
    out = state.doc.write(changes);
  } catch (err) {
    showResultError(saveErrorText(err));
    return;
  }
  // A typed name gets the ending of the kind of file too: without it, or
  // under another kind's, the copy would not open in its app.
  const name = saveName($('out-name').value.trim() || state.name, state.kind);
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

// The section takes the focus, so its name is what a screen reader says
// first: the error line, not the hidden heading over a good copy. saved: the
// copy was written and handed to the browser, so it can be downloaded again.
function showResultError(text, { saved = false } = {}) {
  const box = $('result');
  box.hidden = false;
  box.setAttribute('aria-labelledby', 'result-error');
  $('result-sub').textContent = '';
  $('after-card').replaceChildren();
  $('after-hidden').replaceChildren();
  $('verify').className = 'verify found';
  $('verify').replaceChildren(h('p', { class: 'verdict-line', id: 'result-error', text }));
  $('result-title').hidden = true;
  $('download-again').hidden = !saved;
  $('mac-note').hidden = true;
  showSection(box);
}

// The result appears at once and takes the focus; the scroll to it is
// smooth only when motion is welcome.
function showSection(box) {
  box.focus({ preventScroll: true });
  box.scrollIntoView({ block: 'start', behavior: reduceMotion() ? 'auto' : 'smooth' });
}

function showResult(changes, out) {
  const box = $('result');
  box.hidden = false;
  box.setAttribute('aria-labelledby', 'result-title');
  $('download-again').hidden = false;
  $('result-title').hidden = false;
  let after;
  try {
    after = state.doc.reread(out);
  } catch {
    showResultError(rereadErrorText(), { saved: true });
    return;
  }
  const fields = markOptional(model.fieldList(state.kind, after.values));
  const changed = new Set();
  for (const f of state.fields) {
    const was = state.doc.values[f.key];
    const now = after.values[f.key];
    if (f.type === 'date' ? !model.sameDateValue(was, now) : (was ?? null) !== (now ?? null)) changed.add(f.key);
  }
  const allFields = [...fields, ...state.fields.filter((f) => !fields.some((x) => x.key === f.key) && changed.has(f.key))];
  const nChanged = changed.size;
  const summary = changes.removeAll ? 'All metadata was removed.'
    : nChanged === 0 ? 'No details changed.'
      : nChanged === 1 ? 'One detail changed.' : `${nChanged} details changed.`;
  $('result-sub').replaceChildren('Saved as “', h('bdi', { text: state.saved.name }), `” to your downloads. ${summary}`);
  $('after-card').replaceChildren(metaCard(allFields, after.values, { changed }));
  renderAfterHidden(after);
  $('mac-note').hidden = !isMac();

  const v = $('verify');
  v.className = 'verify busy';
  v.replaceChildren(h('p', { class: 'verdict-line', text: 'Looking for the old values in the saved file…' }));
  showSection(box);
  // Let the page paint first: searching a large file takes a moment.
  setTimeout(() => verify(out, after), 30);
}

// What else in the saved copy can name people, read back from it: what is
// still there (comments, attachments...) and what the copy left out.
function renderAfterHidden(after) {
  const box = $('after-hidden');
  box.replaceChildren();
  const before = state.doc.hidden ?? [];
  const still = after.hidden ?? [];
  const gone = hiddenGone(before, still);
  if (state.doc.older?.length && !after.older?.length) gone.unshift('earlier version');
  if (gone.length) {
    const list = gone.length > 1 ? `${gone.slice(0, -1).join(', ')} and ${gone.at(-1)}` : gone[0];
    box.append(h('p', { text: `The saved copy no longer has the ${list} the original had.` }));
  }
  if (still.length) {
    box.append(h('p', { text: still.length === 1 ? 'One thing in the saved copy is still worth a look:' : 'A few things in the saved copy are still worth a look:' }));
    for (const n of still) box.append(h('div', { class: 'finding', role: 'note' }, noteText(n)));
  }
}

// An old value as the struck list shows it: dates in the reader's time.
function shownOld(item) {
  const s = String(item.shown);
  if (/^\s*D:\d{8}|^\d{4}-\d{2}-\d{2}T/.test(s)) {
    const f = model.isoToForm(s);
    const ms = f.local ? model.instantOf(model.formToIso(f)) : null;
    if (ms != null) return fmtDate.format(new Date(ms));
  }
  return s;
}

const oldLabel = (item) => item.label.replace(/, earlier version$/, ' in the earlier version');

function verify(out, after) {
  const v = $('verify');
  const items = model.oldValuesToCheck(state.fields, state.doc.raw, after.values, state.doc.extra, state.doc.older);
  if (!items.length) {
    v.className = 'verify';
    v.replaceChildren(h('p', { class: 'verdict-line', text: 'There were no old values to look for.' }));
    return;
  }
  const terms = [...new Set(items.flatMap((i) => i.terms))];
  let checked;
  const report = {};
  try {
    checked = checkGone(out, terms, {}, report);
  } catch (err) {
    v.className = 'verify';
    v.replaceChildren(h('p', { class: 'verdict-line', text: searchErrorText(err) }));
    return;
  }
  const results = new Map(checked.map((r) => [r.value, r]));
  const isFound = (i) => i.terms.some((t) => results.get(t)?.found.length);
  // Found only in the page text, a font or the colour profile, the list says so.
  const where = (i) => whereStill(i.terms.map((t) => results.get(t)).filter(Boolean));
  const found = items.filter(isFound);
  const earlier = items.filter((i) => i.older && !i.date);
  // Parts too big to search whole (long videos, for example) were searched at their start.
  const partial = report.partial?.length ?? 0;
  const partialLine = partial
    ? ` ${partial === 1 ? 'One part was' : `${partial} parts were`} too large to search whole (a long video, for example), so metaset searched only the first megabyte of ${partial === 1 ? 'it' : 'each'}.`
    : '';
  const searched = partial ? 'metaset searched the file, including inside compressed parts,' : 'metaset searched every byte, including inside compressed parts,';
  // Long lists (an InDesign History, say) were checked for their first values only.
  const skipped = model.longLists(state.doc.extra);
  const skippedLine = skipped.length
    ? skipped.map((x) => ` ${x.label} is a long list, so only its first ${model.MAX_LIST_VALUES} values were looked for; ${x.count === 1 ? 'one more was' : `${x.count} more were`} not.`).join('')
    : '';
  // Each value in its own bdi, so two right-to-left values in a row keep their order.
  const earlierLine = earlier.length
    ? [' That includes ', ...earlier.flatMap((i, k) => [k ? ', ' : null, '“', h('bdi', { text: i.shown }), '”']), ' from the earlier version that was still inside your file.']
    : [];
  // Found values first, then the gone ones, the earlier version's first.
  const ordered = [...found, ...items.filter((i) => !isFound(i) && i.older), ...items.filter((i) => !isFound(i) && !i.older)];
  const list = h('ul', { class: 'gone', 'aria-label': found.length ? 'Old values, and whether they are still in the saved file' : 'Old values that are gone' },
    ordered.map((i) => (isFound(i)
      ? h('li', { class: 'found' }, h('span', { class: 'still', dir: 'auto', text: shownOld(i) }), h('span', { class: 'what', text: `${oldLabel(i)}, ${where(i)}` }))
      : h('li', {}, h('s', { dir: 'auto', text: shownOld(i) }), h('span', { class: 'what' }, oldLabel(i), h('span', { class: 'visually-hidden', text: ', not found' }))))));
  const n = items.length === 1 ? 'one old value' : `${items.length} old values`;
  if (!found.length) {
    v.className = 'verify';
    v.replaceChildren(
      h('p', { class: 'verdict-line', text: model.verifyVerdict(items.length, 0) }),
      h('p', { class: 'verify-detail' }, `${searched} for ${n}.${partialLine}${skippedLine}`, earlierLine),
      list,
    );
    strike(list);
    return;
  }
  v.className = 'verify found';
  v.replaceChildren(
    h('p', { class: 'verdict-line', text: model.verifyVerdict(items.length, found.length) }),
    h('p', { class: 'verify-detail', text: `${searched} for ${n}.${partialLine}${skippedLine} It only changes the metadata. If the same words appear in the document itself, for example your name in the text, they stay there.${model.notFoundText(items.length, found.length)}` }),
    list,
  );
}

// Motion 2: once the check finds nothing, each old value is struck through.
function strike(list) {
  if (reduceMotion()) return;
  [...list.querySelectorAll('s')].forEach((s, i) => s.animate(
    [{ backgroundSize: '0% 3px' }, { backgroundSize: '100% 3px' }],
    { duration: 320, delay: 60 * i, easing: EASE_OUT, fill: 'backwards' },
  ));
}

// ---------------------------------------------------------------- render

function render() {
  $('intro').hidden = true;
  $('file').hidden = false;
  $('result').hidden = true;
  $('file-name').textContent = model.showControls(state.name);
  const facts = [KIND_NAMES[state.kind] ?? 'File'];
  if (state.doc.facts.pages) facts.push(state.doc.facts.pages === 1 ? '1 page' : `${state.doc.facts.pages} pages`);
  facts.push(state.bytes.length < 1e6 ? `${Math.max(1, Math.round(state.bytes.length / 1024))} KB` : `${(state.bytes.length / 1e6).toFixed(1)} MB`);
  $('file-facts').textContent = facts.join(', ');

  state.fields = markOptional(state.fields);
  $('verdict-line').textContent = state.doc.flags.encrypted
    ? "This file is encrypted, so metaset can't change it."
    : model.showControls(model.verdictLine(state.kind, state.doc.values));
  renderFlags();

  const form = $('edit-form');
  form.hidden = !!state.doc.flags.encrypted;
  $('remove-all').checked = false;
  $('remove-all').closest('.tile').classList.remove('on');
  $('out-name').value = saveName(state.name, state.kind);
  spoken = '';
  $('warnings').replaceChildren();
  renderPreset();
  renderFields();
  update();
  $('file-name').setAttribute('tabindex', '-1');
  $('file-name').focus();
}

function reset() {
  state = null;
  opening++;
  $('file').hidden = true;
  $('intro').hidden = false;
  showMessage('');
  $('file-input').value = '';
  $('dropzone').focus();
}

// ---------------------------------------------------------------- sample

// The sample is an app file like style.css: fetched from this site (or the
// offline cache) and then opened exactly like a file you drop in.
const SAMPLES = {
  pdf: { url: 'examples/jane-doe-cv.pdf', name: 'jane-doe-cv.pdf', type: 'application/pdf' },
  docx: {
    url: 'examples/jane-doe-cover-letter.docx', name: 'jane-doe-cover-letter.docx',
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  },
};

async function openSample(id = 'pdf') {
  const s = SAMPLES[id];
  if (!s) return false;
  const run = ++opening;
  showMessage('');
  let file;
  try {
    const res = await fetch(s.url);
    if (!res.ok) throw new Error(String(res.status));
    file = new File([await res.blob()], s.name, { type: s.type });
  } catch {
    if (run === opening) showMessage("metaset couldn't load the sample file. Check your connection and try again.");
    return false;
  }
  if (run !== opening) return false;
  return openBlob(file, run);
}

// ?sample=pdf (or docx) opens a sample, and &preset=<id> then picks that preset
// (used for the README screenshot).
async function openFromAddress() {
  const q = new URLSearchParams(location.search);
  if (!q.has('sample')) return;
  const opened = await openSample(q.get('sample') || 'pdf');
  const id = q.get('preset');
  if (!opened || !id || !presetsFor(state.kind).some((p) => p.id === id)) return;
  choosePreset(id);
}

// ---------------------------------------------------------------- updates

// sw.js answers from the network first, so a new deploy normally shows on
// the next visit. When a new version takes over while this page is open
// (for example the network was slow at load), reload once if no file is
// open; with a file open, only offer a reload. The note's live region is on
// the page from the start and the note is written into it, because a screen
// reader reads out a region whose text changes, not a hidden one shown.
function watchForUpdates() {
  const sw = navigator.serviceWorker;
  const hadController = !!sw.controller;
  let reloading = false;
  sw.addEventListener('controllerchange', () => {
    if (!hadController || reloading) return;
    if (!state) {
      reloading = true;
      location.reload();
      return;
    }
    const note = $('update-note');
    if (note.children.length) return;
    note.replaceChildren('A new version of metaset is ready. ',
      h('button', { type: 'button', class: 'link', text: 'Reload', onclick: () => location.reload() }),
      ' when you are done with this file.');
  });
}

// ---------------------------------------------------------------- wiring

function pick() {
  $('file-input').click();
}

function init() {
  $('dropzone').addEventListener('click', pick);
  $('try-sample').addEventListener('click', () => openSample('pdf'));
  $('try-sample-docx').addEventListener('click', () => openSample('docx'));
  $('open-another').addEventListener('click', () => { reset(); pick(); });
  $('file-input').addEventListener('change', (e) => {
    const f = e.target.files?.[0];
    if (f) openBlob(f);
  });
  $('preset-tiles').addEventListener('keydown', onTileKey);
  $('remove-all').addEventListener('change', (e) => {
    state.removeAll = e.target.checked;
    e.target.closest('.tile').classList.toggle('on', state.removeAll);
    setDisabled($('fields'), state.removeAll);
    $('sheet').classList.toggle('off', state.removeAll);
    for (const el of $('preset').querySelectorAll('.tile[role=radio], #preset-options select, #preset-warnings button')) el.disabled = state.removeAll;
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
    openDropped(e.dataTransfer.files ?? []);
  });

  if ('serviceWorker' in navigator && location.protocol !== 'file:') {
    watchForUpdates();
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then((reg) => {
      // A tab left open for days still learns about a new version.
      let last = Date.now();
      document.addEventListener('visibilitychange', () => {
        if (document.visibilityState !== 'visible' || Date.now() - last < 3600e3) return;
        last = Date.now();
        reg.update().catch(() => {});
      });
    }).catch(() => {});
  }
  openFromAddress();
}

init();
