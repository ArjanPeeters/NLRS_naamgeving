'use strict';
/* NLRS naamgenerator. Tabellen en teksten komen uit data.js (build_data.py <- Excel).

   GENS: één regel per RESULTAAT-formule van tabblad "VOL_Naamgeving Objecten".
   [Excel-rij met de invoercellen, veld per kolom B..H]
     tabelnaam   keuzelijst; de code uit de tabel komt in de naam (= VLOOKUP in de Excel)
     a+b         keuzelijst uit twee tabellen
     tabel:name  keuzelijst, maar de náám komt in de naam (Line Style gebruikt de category voluit)
     text        vrij tekstveld     =XX  vaste waarde     -  kolom niet gebruikt
     ?           optioneel: leeg = positie vervalt        @ref  naslaglijst onder het veld
   De naam is altijd: alle ingevulde posities aan elkaar met "_" (= CONCATENATE). */
const GROUP = { cattype: 'Category types', cat: 'Categories', profile: 'Profile types (3.2.2)',
  host: 'Plaatsingswijze (3.1.4)', lab: 'Labels', sym: 'Symbols' };
const REFS = { attributen: ['Attribuutcodes en spelregels', '-'], dims: ['Afkortingen afmetingen', ' '],
  dimtypes: ['Types dimension style', '-'] };

const GENS = [
  [5,   'land sfb1 cat host text@attributen lev6 lev7'],
  [11,  'land sfb1 cat - text@attributen lev6 lev7'],
  [17,  'text@attributen lev6? text? text@dims? text?'],
  // Excel gebruikt hier dezelfde lijsten als bij loadable families; de profile-codes
  // (PR en tabel 3.2.2) zijn als extra keuze toegevoegd.
  [23,  'land sfb1 cattype+cat profile+host text@attributen lev6 lev7'],
  [29,  'land sfb1 =GA =UN text@attributen lev6 lev7'],
  [35,  'land sfb1 =SYM sym text@attributen lev6 lev7'],
  [41,  'land sfb1 labsym lab+sym text@attributen lev6 lev7'],
  [47,  'land sfb1 =TAG catmc text lev6 lev7'],
  [53,  'land text lev7'],
  [59,  'land sfb3 pat text text? lev7'],
  [65,  'land sfb3 =FR pat text transp lev7'],
  [71,  'land text lev7'],
  [77,  'land cat:name text@subcats lev7'],
  [83,  'land text text lev7'],
  [89,  'land text units text@dimtypes lev7'],
  [107, 'land kennis text'],
  [113, 'land kennis viewtype text schaal? lev7'],
  [119, 'land sfb1 catmc filter text lev7'],
  [125, 'land sfb3 text lev6 lev7'],
  [131, 'land asset text lev7'],
  [161, 'land paramtype text'],
].map(parse);

function parse([row, spec]) {
  const T = DATA.tables, b = DATA.blocks[row];
  // ponytail: <pos7> kent in de Excel geen "gen", terwijl het AFK-tabblad het overal gebruikt
  if (!T.lev7.some(r => r[1] === 'gen')) T.lev7.push(['generieke content', 'gen']);
  const fields = [];
  spec.split(' ').forEach((tok, i) => {
    if (tok === '-') return;
    const col = 'BCDEFGH'[i];
    const f = { col, pos: i + 1, label: b.label[col], help: b.help[col], example: b.example[col] };
    if (tok.endsWith('?')) { f.optional = true; tok = tok.slice(0, -1); }
    [tok, f.ref] = tok.split('@');
    [tok, f.useName] = tok.split(':');
    if (tok[0] === '=') { f.kind = 'fixed'; f.value = tok.slice(1); }
    else if (tok === 'text') f.kind = 'text';
    else {
      f.kind = tok.startsWith('lev') ? 'combo' : 'select'; // leverancier: lijst + eigen afkorting
      f.groups = tok.split('+').map(t => ({ label: GROUP[t], rows: T[t] }));
    }
    fields.push(f);
  });
  const [title, note] = b.title.split(/\s*\((.*)\)$/);
  return { row, title, note, fields, expected: b.expected };
}

const optionValue = (f, [name, code]) => (f.useName ? name : code);

/* Waarde van het Excel-voorbeeld: naam -> code via dezelfde tabel als de keuzelijst. */
function exampleValue(f) {
  if (f.kind === 'fixed') return f.value;
  if (f.kind === 'text') return f.example;
  const rows = f.groups.flatMap(g => g.rows), ex = f.example.toLowerCase();
  const hit = rows.find(r => r[0].toLowerCase() === ex) || rows.find(r => r[1].toLowerCase() === ex);
  return hit ? optionValue(f, hit) : f.kind === 'combo' ? f.example : optionValue(f, rows[0]);
}

function defaults(gen, withText) {
  return Object.fromEntries(gen.fields.map(f => [f.col, f.kind === 'text' && !withText ? '' : exampleValue(f)]));
}

function buildName(gen, vals) {
  const parts = gen.fields.map(f => ({ f, v: (vals[f.col] || '').trim() }));
  return {
    parts,
    name: parts.map(p => p.v).filter(Boolean).join('_'),
    missing: parts.filter(p => !p.v && !p.f.optional).map(p => p.f),
  };
}

if (typeof module !== 'undefined') module.exports = { GENS, defaults, buildName };

/* ---------------------------------- UI ---------------------------------- */
if (typeof document !== 'undefined') {
  const $ = id => document.getElementById(id);
  const h = (tag, props, ...kids) => {
    const e = Object.assign(document.createElement(tag), props);
    e.append(...kids.flat().filter(k => k != null));
    return e;
  };
  const LS_KEY = 'nlrs_saved';
  const state = {}; // ingevulde waarden per generator, zodat wisselen niets wist
  let saved = [];
  try { saved = JSON.parse(localStorage.getItem(LS_KEY) || '[]'); } catch { /* leeg beginnen */ }

  const gen = () => GENS[$('gen').value];

  function fieldEl(f, vals) {
    const opts = rows => rows.map(r =>
      h('option', { value: optionValue(f, r) }, f.useName || !r[1] ? r[0] : `${r[1]} — ${r[0]}`));
    const extra = [];
    let ctl;
    if (f.kind === 'select') {
      ctl = h('select', { className: 'form-select' },
        f.groups.length > 1 ? f.groups.map(g => h('optgroup', { label: g.label }, opts(g.rows))) : opts(f.groups[0].rows));
    } else {
      ctl = h('input', { className: 'form-control', autocomplete: 'off', disabled: f.kind === 'fixed',
        placeholder: f.optional ? 'optioneel' : f.example });
      if (f.kind === 'combo' || f.ref === 'subcats') {
        const dl = h('datalist', { id: 'dl' + f.col },
          f.kind === 'combo' ? f.groups[0].rows.map(r => h('option', { value: r[1] }, r[0])) : []);
        ctl.setAttribute('list', dl.id);
        extra.push(dl);
      }
    }
    // ponytail: bij dubbele codes in een lijst (bv. f2) toont de select na wisselen de eerste; de naam blijft goed
    ctl.value = vals[f.col];
    ctl.id = 'f' + f.col;
    ctl.classList.add('p' + f.pos);
    ctl.addEventListener('input', () => { vals[f.col] = ctl.value; update(); });

    if (REFS[f.ref]) {
      const [title, sep] = REFS[f.ref];
      extra.push(h('details', { className: 'small mt-1' }, h('summary', {}, title),
        DATA.refs[f.ref].map(([name, code]) => h('button', {
          type: 'button', className: 'btn btn-sm btn-outline-secondary m-1', title: name + ' — klik om toe te voegen',
          onclick: () => { ctl.value += (ctl.value ? sep : '') + code; ctl.dispatchEvent(new Event('input')); },
        }, code, h('span', { className: 'text-secondary' }, ' ' + name))),
        f.ref === 'attributen' ? h('ul', { className: 'mt-2 mb-0' }, DATA.refs.spelregels.map(t => h('li', {}, t))) : null));
    }
    return h('div', { className: 'field-col text-start' },
      h('label', { className: 'form-label small mb-1', htmlFor: ctl.id },
        h('span', { className: 'badge me-1 b' + f.pos }, String(f.pos)), f.label),
      ctl,
      h('div', { className: 'form-text' }, f.help),
      extra);
  }

  function render() {
    const g = gen(), vals = (state[g.row] ??= defaults(g));
    $('note').textContent = g.note || '';
    $('fields').replaceChildren(...g.fields.map(f => fieldEl(f, vals)));
    update();
  }

  function update() {
    const g = gen(), vals = state[g.row], { parts, name, missing } = buildName(g, vals);
    // Line Style: subcategories van de gekozen category als suggestie
    const dl = $('dlD'), catField = g.fields.find(f => f.useName);
    if (dl && catField) {
      dl.replaceChildren(...(DATA.subcats[vals[catField.col]] || [])
        .map(n => h('option', { value: n.replace(/\s*\/\s*/g, '-') })));
    }
    const shown = parts.filter(p => p.v || !p.f.optional);
    $('name').replaceChildren(...shown.flatMap((p, i) => [
      i ? h('span', { className: 'sep' }, '_') : [],
      p.v ? h('span', { className: 't' + p.f.pos }, p.v) : h('span', { className: 'missing' }, `‹${p.f.label}›`),
    ]));
    const underscore = parts.filter(p => p.f.kind !== 'select' && p.v.includes('_')).map(p => p.f.label);
    $('msg').textContent = missing.length ? 'Nog invullen: ' + missing.map(f => f.label).join(', ')
      : underscore.length ? `Let op: "_" scheidt de posities — gebruik "-" binnen ${underscore.join(', ')}.` : '';
    $('copy').disabled = missing.length > 0;
    $('copy').dataset.name = name;
  }

  async function copy(text, btn) {
    const old = btn.textContent;
    try { await navigator.clipboard.writeText(text); btn.textContent = 'Gekopieerd ✓'; }
    catch { btn.textContent = 'Kopiëren mislukt — selecteer de tekst'; }
    setTimeout(() => { btn.textContent = old; }, 1500);
  }

  function renderSaved() {
    localStorage.setItem(LS_KEY, JSON.stringify(saved));
    $('saved').hidden = !saved.length;
    $('saved_list').replaceChildren(...saved.map((n, i) => h('li', { className: 'list-group-item d-flex align-items-center gap-2' },
      h('code', { className: 'flex-grow-1 text-start' }, n),
      h('button', { className: 'btn btn-sm btn-outline-secondary', onclick: e => copy(n, e.target) }, 'Kopieer'),
      h('button', { className: 'btn btn-sm btn-outline-danger', title: 'Verwijder', ariaLabel: 'Verwijder ' + n,
        onclick: () => { saved.splice(i, 1); renderSaved(); } }, '×'))));
  }

  $('gen').append(...GENS.map((g, i) => h('option', { value: i }, g.title)));
  $('gen').addEventListener('change', render);
  $('copy').addEventListener('click', e => {
    const n = e.target.dataset.name;
    copy(n, e.target);
    if (!saved.includes(n)) { saved.unshift(n); renderSaved(); }
  });
  $('copy_all').addEventListener('click', e => copy(saved.join('\n'), e.target));
  $('clear').addEventListener('click', () => { if (confirm('Hele lijst wissen?')) { saved = []; renderSaved(); } });

  $('info').append(...DATA.info.map(b => h('details', { className: 'mb-2' }, h('summary', {}, b.title),
    h('dl', { className: 'mt-2' }, b.rows.flatMap(([k, v, url]) => [
      h('dt', {}, k), v ? h('dd', {}, url ? h('a', { href: url, target: '_blank', rel: 'noopener' }, v) : v) : null])))));
  $('versie').textContent = `${DATA.versie} · ${DATA.datum}`;
  render();
  renderSaved();
}
