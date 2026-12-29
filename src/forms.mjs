// Reads the named fields of filled-in Word forms (.docx): content controls with a title or tag, and legacy form fields.
// Rule: whatever is not clear goes to the list of problems. Nothing is guessed.
import { unzipSync, strFromU8 } from 'fflate';

const char = n => n > 0 && n < 0x110000 ? String.fromCodePoint(n) : '\ufffd';
const unesc = s => s.includes('&') ? s.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(lt|gt|quot|apos|amp));/gi, (all, h, d, n) => n ? { lt: '<', gt: '>', quot: '"', apos: "'", amp: '&' }[n.toLowerCase()] : char(h ? parseInt(h, 16) : +d)) : s;

// XML -> tree of { n: name without prefix, a: attributes without prefix, c: children, t: text }
export function parseXml(xml) {
  const root = { n: '', a: {}, c: [] }, open = [root]; let pos = 0;
  while (pos < xml.length) {
    const lt = xml.indexOf('<', pos), top = open.at(-1);
    if (lt !== pos) { const t = xml.slice(pos, lt < 0 ? undefined : lt); if (t) top.c.push({ n: '#', a: {}, c: [], t: unesc(t) }); if (lt < 0) break; }
    if (xml.startsWith('<!--', lt)) { pos = xml.indexOf('-->', lt) + 3; if (pos < 3) throw new Error('damaged'); continue; }
    if (xml.startsWith('<![CDATA[', lt)) { const e = xml.indexOf(']]>', lt); if (e < 0) throw new Error('damaged'); top.c.push({ n: '#', a: {}, c: [], t: xml.slice(lt + 9, e) }); pos = e + 3; continue; }
    if (xml[lt + 1] === '?' || xml[lt + 1] === '!') { pos = xml.indexOf('>', lt) + 1; if (!pos) throw new Error('damaged'); continue; }
    const m = /<(\/?)(?:[^\s<>\/:]+:)?([^\s<>\/:]+)((?:[^<>"']|"[^"]*"|'[^']*')*)>/y; m.lastIndex = lt; const x = m.exec(xml);
    if (!x) throw new Error('damaged'); pos = m.lastIndex;
    if (x[1]) { if (open.length < 2 || open.pop().n !== x[2]) throw new Error('damaged'); continue; }
    const node = { n: x[2], a: {}, c: [] }; for (const y of x[3].matchAll(/\s([^\s=\/"']{1,200})\s*=\s*(?:"([^"]*)"|'([^']*)')/g)) node.a[y[1].replace(/^.*:/, '')] = unesc(y[2] ?? y[3]);
    top.c.push(node); if (!x[3].endsWith('/')) open.push(node);
  }
  if (open.length > 1) throw new Error('damaged');
  return root;
}
const kid = (node, name) => node?.c.find(x => x.n === name);
const on = node => !!node && !/^(0|false|off)$/i.test(node.a.val ?? '1');
const clean = s => s.replace(/[\u2002\u00a0]/g, ' ').split('\n').map(l => l.trimEnd()).join('\n').trim();
const flat = s => s.split(/\s/).filter(Boolean).join(' ');
export const short = (s, n) => s.length > n ? s.slice(0, n) + '…' : s;
const SYMBOLS = { fe: '☒', a8: '☐', fc: '✓', fb: '✗', '6f': '☐', '78': '☒', '71': '☐', '72': '☐' }, SYMBOLS2 = { '50': '✓', '52': '☑', '53': '☒', '54': '☒', '4f': '✗', a3: '☐', '2a': '☐', '30': '☐' };
// Symbol fonts show other characters than the ones that are stored
const symbol = (code, font) => /wingdings 2/i.test(font || '') ? SYMBOLS2[code.toLowerCase().slice(-2)] || '\ufffd' : /wingdings/i.test(font || '') ? SYMBOLS[code.toLowerCase().slice(-2)] || '\ufffd' : /^f0/i.test(code) ? '\ufffd' : char(parseInt(code, 16));
const TICKED = /^[☒☑✓✔✗✘xX×]$/, UNTICKED = /^[☐□◻○]$/;

const dir = p => p.slice(0, p.lastIndexOf('/') + 1);
function resolve(base, target) {
  if (target.startsWith('/')) return target.slice(1);
  const out = dir(base).split('/').filter(Boolean); for (const x of target.split('/')) { if (x === '..') out.pop(); else if (x && x !== '.') out.push(x); } return out.join('/');
}

// One file -> { fields: [{ key, title, tag, values: [text] }], unnamed: [text], notes: [text] }
export function readForm(bytes) {
  try { return read(bytes); } catch (e) { if (e instanceof RangeError) throw new Error('This Word file is nested too deeply to be read.'); throw e; }
}
function read(bytes) {
  if (bytes[0] === 0xd0 && bytes[1] === 0xcf) throw new Error('This is an old .doc file or it has a password. Open it in Word and save it as .docx without a password.');
  let files; try { files = unzipSync(bytes, { filter: f => /\.(xml|rels)$/i.test(f.name) && f.originalSize < 2e8 }); } catch { throw new Error('This is not a Word file (.docx), or it is damaged.'); }
  const trees = new Map(), tree = path => { if (!trees.has(path)) trees.set(path, load(path)); return trees.get(path); };
  const load = path => { if (!files[path]) return null; const b = files[path], s = b[0] === 0xff && b[1] === 0xfe ? new TextDecoder('utf-16le').decode(b) : strFromU8(b); try { return parseXml(s.replace(/^\ufeff/, '')); } catch { throw new Error('This Word file is damaged.'); } };
  const rels = path => (kid(tree(dir(path) + '_rels/' + path.slice(dir(path).length) + '.rels') || undefined, 'Relationships')?.c || []).filter(r => r.a.TargetMode !== 'External' && r.a.Target).map(r => ({ type: (r.a.Type || '').replace(/^.*\//, ''), path: resolve(path, r.a.Target) }));
  const main = rels('').find(r => r.type === 'officeDocument')?.path, doc = main && tree(main);
  if (!doc || !kid(doc, 'document')) throw new Error('This is not a Word document.');

  // Fields can be linked to data in the file. Word shows that data when it opens the file, so a difference must be reported.
  const stores = new Map(); for (const [id, path] of [['{6C3C8BC8-F283-45AE-878A-BAB7291924A1}', 'docProps/core.xml'], ['{6668398D-A668-4E3E-A5EB-62B293D839F1}', 'docProps/app.xml']]) if (files[path]) stores.set(id, path);
  for (const r of rels(main).filter(r => r.type === 'customXml' && files[r.path])) for (const q of rels(r.path)) { let id; try { id = kid(tree(q.path), 'datastoreItem')?.a.itemID; } catch { /* reported by the main part if it matters */ } if (id) stores.set(id.toUpperCase(), r.path); }
  const textOf = node => node.n === '#' ? node.t : node.c.map(textOf).join('');
  function linked(bind) {
    const path = stores.get((bind.a.storeItemID || '').toUpperCase()), steps = (bind.a.xpath || '').match(/\/[^\/]+/g); if (!path || !steps) return null;
    let at; try { at = tree(path); } catch { return null; }
    for (const step of steps) {
      const m = step.match(/^\/(@)?(?:[\w.-]+:)?([\w.-]+)(?:\[(\d+)\])?$/); if (!m || !at) return null;
      if (m[1]) return at.a[m[2]] ?? null; at = at.c.filter(x => x.n === m[2])[(m[3] || 1) - 1];
    }
    return at && !at.c.some(x => x.n !== '#') ? textOf(at) : null;
  }

  // The prompts of the fields, such as “Click or tap here to enter text.”
  const prompts = new Map(), book = rels(main).find(r => r.type === 'glossaryDocument')?.path, parts2 = book && files[book] ? kid(kid(tree(book), 'glossaryDocument'), 'docParts') : null;
  const shownText = node => node.n === 't' ? textOf(node) : /Pr$/.test(node.n) ? '' : node.n === 'p' ? node.c.map(shownText).join('') + '\n' : /^(br|cr|tab)$/.test(node.n) ? ' ' : node.c.map(shownText).join('');
  for (const d of parts2?.c || []) if (d.n === 'docPart') { const name = kid(kid(d, 'docPartPr'), 'name')?.a.val, body = kid(d, 'docPartBody'); if (name && body) prompts.set(name, flat(shownText(body))); }

  const byKey = new Map(), unnamed = [], notes = new Set(), stack = [], outside = [], untouched = [], slots = new Map(); let repeating = 0, line = '', slot = '', label = '';
  const free = () => stack.every(f => f.group); // not inside a field
  const owner = () => stack.findLast(f => f.named) || stack.findLast(f => f.kind !== 'plain');
  const add = text => { if (stack.length > 500) throw new RangeError(); const code = stack.find(f => f.code); if (code) { if (code.data && text.trim()) code.lost = true; return; } const f = owner(); if (f) f.text += text; else if (free()) line += text; };
  const field = (kind, title, tag) => ({ kind, title, tag, named: !!(title || tag), text: '', has: false });
  function finish(f, value, box) {
    if (value === undefined) value = clean(f.text);
    if (!f.named) { if (f.kind === 'plain') return; if (!stack.some(x => x.named)) { if (value && !(box && value === 'No')) unnamed.push(value); } else if (value && f.kind === 'legacy') add(value); return; }
    const up = stack.findLast(x => x.named); if (up) up.has = true;
    if (free()) { newLine(); const n = (slots.get(f.kind + f.tag + '\0' + f.title) || 0) + 1; slots.set(f.kind + f.tag + '\0' + f.title, n); slot = `${f.kind}\0${f.tag}\0${f.title}\0${n}`; label = `after “${f.title || f.tag}”`; }
    if (f.has && !value) return; // only holds other fields
    const key = f.kind + '\0' + f.tag + '\0' + f.title; if (!byKey.has(key)) byKey.set(key, { key, title: f.title, tag: f.tag, values: [] }); const g = byKey.get(key); g.values.push(value); if (repeating) g.repeated = true;
  }

  function control(node) {
    const p = kid(node, 'sdtPr') || { c: [] }, content = kid(node, 'sdtContent'), f = field('control', clean(kid(p, 'alias')?.a.val || ''), clean(kid(p, 'tag')?.a.val || '')), name = f.title || f.tag;
    if (kid(p, 'docPartObj')) { if (content) walk(content); return; } // table of contents, page numbers
    if (kid(p, 'group') && !f.named) { f.kind = 'plain'; f.group = true; } // only protects the text around the fields
    const repeats = !!kid(p, 'repeatingSection'); if (repeats) notes.add(`Repeating section${name ? ` “${name}”` : ''}: the values of all its entries are joined with “ | ”.`);
    const bind = kid(p, 'dataBinding');
    const box = kid(p, 'checkbox'), empty = on(kid(p, 'showingPlcHdr'));
    const outer = stack.findLast(o => o.named), before = outer?.text;
    if (repeats) repeating++; stack.push(f); if (content) walk(content); stack.length = stack.indexOf(f); if (repeats) repeating--;
    if (empty && f.named && !box && !kid(p, 'picture') && flat(f.text)) { const known = prompts.get(kid(kid(p, 'placeholder'), 'docPart')?.a.val), shown = flat(f.text); if (known !== undefined && known !== shown) notes.add(`“${name}” shows “${short(shown, 200)}”, but Word has marked it as not filled in. The cell is empty.`); else if (known === undefined) untouched.push({ key: f.kind + '\0' + f.tag + '\0' + f.title, name, shown }); }
    if (empty && !f.named && outer) outer.text = before; // a prompt like “[Type your name]” inside another field
    if (bind && f.named && !f.has) {
      const data = linked(bind), shown = empty ? '' : clean(f.text), date = kid(p, 'date'), items = (kid(p, 'dropDownList') || kid(p, 'comboBox'))?.c.filter(x => x.n === 'listItem') || [];
      const same = data === null || data.includes('<pkg:package') || (box ? /^(1|true)$/i.test(data.trim()) === (kid(box, 'checked') ? on(kid(box, 'checked')) : false) : flat(data) === flat(shown) || items.some(x => x.a.value === data && flat(x.a.displayText || x.a.value) === flat(shown)));
      const sameDate = date && data !== null && (date.a.fullDate && shown ? flat(data) && date.a.fullDate.startsWith(flat(data).slice(0, 10)) : flat(data) === flat(shown));
      if (!same && !sameDate && !kid(p, 'picture')) notes.add(`“${name}” shows “${shown.slice(0, 100)}”, but the data stored in the file says “${flat(data).slice(0, 100)}”. Word may show the stored data. The table has the text that is shown in the document.`);
    }
    if (box) {
      if (!f.named && stack.some(x => x.named)) return; // its symbol is already part of the text around it
      const yes = !!kid(box, 'checked') && on(kid(box, 'checked')), sign = state => { const n = kid(box, state); return n?.a.val ? symbol(n.a.val, n.a.font) : ''; }, shown = clean(f.text);
      const a = sign('checkedState'), b = sign('uncheckedState'), fits = shown === (yes ? a : b) && a !== b ? true : shown === (yes ? b : a) ? a === b : (yes ? TICKED : UNTICKED).test(shown);
      if (!fits) { notes.add(`The box “${name || 'without a name'}” shows “${short(shown, 50)}” but is stored as ${yes ? 'ticked' : 'not ticked'}, so I left it out.`); return finish(f, '', true); }
      return finish(f, yes ? 'Yes' : 'No', true);
    }
    const list = kid(p, 'dropDownList') || kid(p, 'comboBox'), value = clean(f.text);
    if (empty || (list && value && list.c.some(x => x.n === 'listItem' && x.a.value === '' && clean(x.a.displayText || '') === value))) return finish(f, '');
    finish(f);
  }

  function legacyValue(f, data) {
    const box = kid(data, 'checkBox'), list = kid(data, 'ddList');
    if (box) { const c = kid(box, 'checked'); return on(c || kid(box, 'default')) ? 'Yes' : 'No'; }
    if (list) { const items = list.c.filter(x => x.n === 'listEntry'), i = +((kid(list, 'result') || kid(list, 'default'))?.a.val || 0); if (items.length && !items[i]) notes.add(`The list “${f.title}” has a choice that does not exist, so I left it out.`); return clean(items[i]?.a.val || ''); }
    return undefined;
  }

  const newLine = () => { const t = flat(line); if (t) outside.push({ slot, label, text: t }); line = ''; };
  function walk(node) { for (const x of node.c) visit(x); }
  function visit(x) {
    switch (x.n) {
      case '#': return; // only w:t holds text that is shown
      case 'sdt': return control(x);
      case 't': return add(x.c.map(y => y.t || '').join(''));
      case 'r': if (kid(kid(x, 'rPr'), 'vanish') && on(kid(kid(x, 'rPr'), 'vanish'))) { if (owner() && x.c.some(y => y.n === 't')) notes.add('Has hidden text in a field. It is left out.'); return walk({ c: x.c.filter(y => y.n === 'fldChar' || y.n === 'instrText') }); }
        if (['strike', 'dstrike'].some(n => kid(kid(x, 'rPr'), n) && on(kid(kid(x, 'rPr'), n))) && x.c.some(y => y.n === 't')) { if (!free()) { if (owner()) notes.add('Has struck-out text in a field. It is included.'); return walk(x); } line += '[struck out: '; walk(x); line += ']'; return; } return walk(x);
      case 'rt': return; // reading help above East Asian text
      case 'tab': return add('\t'); // tab stops in paragraph properties are never visited
      case 'br': case 'cr': return add('\n');
      case 'noBreakHyphen': return add('-');
      case 'sym': { const t = symbol(x.a.char || '', x.a.font); if (t === '\ufffd' && owner()) notes.add(`A special character in “${owner().title || owner().tag || 'a field'}” is shown as \ufffd.`); return add(t); }
      case 'p': walk(x); if (free()) { newLine(); return; } return add('\n');
      case 'pPr': case 'rPr': case 'tblPr': case 'tcPr': case 'sectPr': case 'sdtPr': case 'delText': return;
      case 'instrText': { const f = stack.findLast(y => y.mark); if (f) f.instr += textOf(x); return; }
      case 'fldSimple': { const data = kid(x, 'ffData'); if (!data && !/^\s*FORMTEXT/i.test(x.a.instr || '')) { const f = field('plain', '', ''); stack.push(f); walk(x); stack.length = stack.indexOf(f); return; } const f = field('legacy', clean(kid(data, 'name')?.a.val || ''), ''); stack.push(f); walk({ c: x.c.filter(y => y !== data) }); stack.length = stack.indexOf(f); return finish(f, data ? legacyValue(f, data) : undefined, !!kid(data, 'checkBox')); }
      case 'del': case 'moveFrom': if (owner()) notes.add('Has tracked changes in a field: deleted text is left out, inserted text is included.'); return;
      case 'ins': case 'moveTo': if (owner()) notes.add('Has tracked changes in a field: deleted text is left out, inserted text is included.'); return walk(x);
      case 'tr': if (kid(kid(x, 'trPr'), 'del')) { notes.add('Has a table row that was deleted with tracked changes. Its fields are left out.'); return; } return walk(x);
      case 'AlternateContent': { const c = kid(x, 'Choice') || kid(x, 'Fallback'); return c && walk(c); } // the same content is stored twice
      case 'blip': case 'imagedata': case 'contentPart': return add('[picture]');
      case 'altChunk': notes.add('Contains another document that Word has not merged yet. I can’t read that part.'); return;
      case 'fldChar': {
        const type = x.a.fldCharType;
        if (type === 'begin') { const data = kid(x, 'ffData'), f = data ? field('legacy', clean(kid(data, 'name')?.a.val || ''), '') : field('plain', '', ''); f.data = data; f.mark = f.code = true; f.instr = ''; stack.push(f); }
        else if (type === 'separate') { const f = stack.findLast(y => y.mark); if (f) { f.code = false; if (!f.data && /^\s*FORMTEXT/i.test(f.instr)) { f.kind = 'legacy'; f.data = { c: [] }; } } }
        else if (type === 'end') { const i = stack.findLastIndex(f => f.mark); if (i >= 0) { const f = stack[i]; stack.splice(i, 1); if (f.lost) notes.add(`The field “${f.title}” is damaged, and I can’t read its text.`); if (f.data) finish(f, legacyValue(f, f.data), !!kid(f.data, 'checkBox')); } }
        return;
      }
      default: return walk(x);
    }
  }
  const parts = [main, ...['header', 'footer', 'footnotes', 'endnotes'].flatMap(type => rels(main).filter(r => r.type === type).map(r => r.path))];
  for (const path of new Set(parts)) {
    const t = path === main ? doc : tree(path); if (!t) { notes.add('A header, footer or footnote is missing in this file.'); continue; }
    stack.length = 0; line = ''; slot = path; label = path === main ? 'before the first field' : 'in a header, footer or footnote'; walk(t); newLine(); if (stack.length) notes.add('A field has no end, so its text may be missing.');
  }
  // LibreOffice changes some fields when it saves a file
  let app = ''; try { const top = files['docProps/app.xml'] && kid(tree('docProps/app.xml'), 'Properties'), n = top && kid(top, 'Application'); if (n) app = textOf(n); } catch { /* not needed for the fields */ }
  if (/LibreOffice|Collabora/i.test(app)) {
    const all = [...byKey.values()];
    if (all.some(f => f.key.startsWith('control'))) notes.add('Saved with LibreOffice. If an answer has several paragraphs, LibreOffice may leave only the first one in the field and put the others behind it. Then the table has only the first one.');
    if (all.some(f => f.key.startsWith('legacy') && / Copy \d+$/.test(f.title))) notes.add('Saved with LibreOffice. It gives fields with the same name new names, such as “Text1 Copy 2”. They have columns of their own.');
  }
  const places = new Set(); for (const [k, n] of slots) for (let i = 1; i <= n; i++) places.add(k.replace(/^(control|legacy)/, '$1\0') + '\0' + i);
  return { fields: [...byKey.values()], unnamed, notes: [...notes], outside, untouched, slots: places };
}

// [{ name, form | error }] -> { columns: [heading], rows: [[file, value...]], problems: [{ file, text }] }
export function makeTable(docs) {
  const problems = [], good = [], known = new Map(), first = { next: null }; // columns as a linked list
  for (const d of docs) {
    if (d.error) { problems.push({ file: d.name, text: d.error + ' Not in the table.' }); continue; }
    const { fields, unnamed, notes } = d.form;
    for (const t of notes) problems.push({ file: d.name, text: t });
    if (unnamed.length) problems.push({ file: d.name, text: `${unnamed.length} filled-in field${unnamed.length > 1 ? 's' : ''} without a name, not in the table: ${unnamed.slice(0, 50).map(t => `“${short(t, 500)}”`).join(', ')}${unnamed.length > 50 ? ` and ${unnamed.length - 50} more` : ''}` });
    if (!fields.length) { problems.push({ file: d.name, text: 'No fields with a name in this file. Not in the table.' }); continue; }
    let at = first; // a new field goes behind the one before it
    for (const f of fields) { let o = known.get(f.key); if (!o) { o = { f, next: at.next }; at.next = o; known.set(f.key, o); } at = o; }
    good.push(d);
  }
  const order = []; for (let o = first.next; o; o = o.next) order.push(o.f);
  if (order.length > 16383) throw new Error('These forms have more different fields than Excel has columns.');
  compare(good, problems);
  const plain = f => f.title || f.tag, count = new Map(); for (const f of order) count.set(plain(f), (count.get(plain(f)) || 0) + 1);
  const used = new Set(['File']), columns = order.map(f => { let h = plain(f); if (count.get(h) > 1 && f.title && f.tag) h += ` (${f.tag})`; let x = h, n = 2; while (used.has(x)) x = `${h} (${n++})`; used.add(x); return x; });
  const rows = good.map(d => {
    const map = new Map(d.form.fields.map(f => [f.key, f])), differs = f => new Set(f.values).size > 1, copies = d.form.fields.some(f => !f.repeated && differs(f)), once = [];
    const row = [d.name, ...order.map((o, i) => {
      const f = map.get(o.key); if (!f) return null;
      if (f.values.length < 2) return f.values[0];
      if (!f.repeated) {
        if (!copies) { once.push(columns[i]); return f.values[0]; }
        problems.push({ file: d.name, text: `“${columns[i]}” is in this file ${f.values.length} times. All of it is in one cell, separated by “ | ”.` });
      }
      return f.values.map(v => v || '(empty)').join(' | ');
    })];
    if (once.length) problems.push({ file: d.name, text: `In this file several times with the same content, so only once in the table: ${short(once.map(c => `“${c}”`).join(', '), 500)}` });
    return row;
  });
  const present = new Map(order.map(o => [o.key, []])); for (const d of good) for (const f of d.form.fields) present.get(f.key).push(d);
  order.forEach((o, i) => {
    const has = present.get(o.key); if (has.length === rows.length) return;
    let where = 'Only in: ' + names(has); if (has.length >= rows.length / 2) { const set = new Set(has); where = 'Not in: ' + names(good.filter(d => !set.has(d))); }
    problems.push({ file: '', text: `“${columns[i]}” is in ${has.length} of ${rows.length} files. ${where}` });
  });
  for (const [h, n] of count) if (n > 1) problems.push({ file: '', text: `${n} different fields are called “${h}”. Each has its own column.` });
  return { columns, rows, problems: merge(problems) };
}
const names = list => list.slice(0, 50).map(d => d.name).join(', ') + (list.length > 50 ? ` and ${list.length - 50} more` : '');

// The same note for many files becomes one line
function merge(problems) {
  const by = new Map(); for (const p of problems) { if (!by.has(p.text)) by.set(p.text, []); by.get(p.text).push(p.file); }
  return [...by].flatMap(([text, files]) => files.length < 3 ? files.map(file => ({ file, text })) : [{ file: `${files.length} files`, text: `${text} Files: ${names(files.map(name => ({ name })))}` }]);
}
const variant = (text, docs, nothing) => `${text ? `“${short(text, 200)}”` : nothing} (${docs.length > 1 ? docs.length + ' files: ' : ''}${docs.slice(0, 10).map(d => d.name).join(', ')}${docs.length > 10 ? ' …' : ''})`;
const variants = (map, nothing) => { const list = [...map].sort((a, b) => b[1].length - a[1].length); return list.slice(0, 20).map(([t, d]) => variant(t, d, nothing)).join(', ') + (list.length > 20 ? ` and ${list.length - 20} more variants` : ''); };
const put = (map, key, value) => { if (!map.has(key)) map.set(key, []); map.get(key).push(value); };

// Compares the files with each other: filled-in fields that Word calls empty, and answers next to the fields
function compare(good, problems) {
  const prompts = new Map(); // field -> text -> files
  for (const d of good) for (const u of d.form.untouched) { if (!prompts.has(u.key)) prompts.set(u.key, { name: u.name, texts: new Map() }); const m = prompts.get(u.key).texts; if (!m.get(u.shown)?.includes(d)) put(m, u.shown, d); }
  for (const { name, texts } of prompts.values()) {
    if (texts.size === 1 && [...texts.values()][0].length > 1) continue; // the same in all files: the text of the prompt
    problems.push({ file: '', text: `“${name}” is empty in the table, because Word marked it as not filled in. But the text there may be an answer: ${variants(texts)}` });
  }

  // Files of the same kind have mostly the same fields
  const same = new Map(); for (const d of good) put(same, d.form.fields.map(f => f.key).sort().join('\n'), d);
  const kinds = []; for (const docs of [...same.values()].sort((a, b) => b.length - a.length)) {
    const keys = new Set(docs[0].form.fields.map(f => f.key)), home = kinds.find(k => { let n = 0; for (const x of keys) if (k.keys.has(x)) n++; return n * 2 >= keys.size + k.keys.size - n; });
    if (home) home.docs.push(...docs); else kinds.push({ keys, docs: [...docs] });
  }
  const alone = kinds.filter(k => k.docs.length === 1).map(k => k.docs[0]);
  if (alone.length) problems.push({ file: '', text: good.length === 1 ? 'This is only one file, so I can’t tell whether somebody typed an answer next to a field.' : `No other file has the same fields, so I can’t tell whether somebody typed an answer next to a field: ${names(alone)}` });

  for (const { docs } of kinds) {
    if (docs.length < 2) continue;
    const spots = new Map(); // place -> file -> lines
    for (const d of docs) for (const o of d.form.outside) { if (!spots.has(o.slot)) spots.set(o.slot, { label: o.label, lines: new Map() }); put(spots.get(o.slot).lines, d, o.text); }
    for (const [slot, { label, lines }] of spots) {
      const key = slot.split('\0'), here = key.length < 4 ? docs : docs.filter(d => d.form.slots.has(slot)); // files in which this place exists
      if (here.length === 1) { problems.push({ file: here[0].name, text: `Text outside the fields at a place that only this file has, ${label}: “${short(lines.get(here[0]).join(' / '), 500)}”` }); continue; }
      const count = list => { const m = new Map(); for (const t of list || []) m.set(t, (m.get(t) || 0) + 1); return m; }, counts = new Map(here.map(d => [d, count(lines.get(d))])), least = new Map(counts.get(here[0]));
      for (const m of counts.values()) for (const [t, n] of least) { const k = Math.min(n, m.get(t) || 0); if (k) least.set(t, k); else least.delete(t); }
      const found = new Map(); for (const d of here) { const left = new Map(least), rest = []; for (const t of lines.get(d) || []) { if (left.get(t)) left.set(t, left.get(t) - 1); else rest.push(t); } put(found, rest.join(' / '), d); }
      if (found.size > 1) problems.push({ file: '', text: `The text outside the fields is not the same in all files, ${label}. Has somebody typed an answer there? ${variants(found, 'nothing')}` });
    }
  }
}
