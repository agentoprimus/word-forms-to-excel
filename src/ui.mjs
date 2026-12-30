import { readForm, makeTable } from './forms.mjs';
import { workbook } from './xlsx.mjs';
import { unzipSync } from 'fflate';
import { example, fill } from './example.mjs';
// Some programs write UTF-8 names into a ZIP without saying so
const fixName = n => { if (!/[\x80-\xff]/.test(n) || /[^\x00-\xff]/.test(n)) return n; try { return new TextDecoder('utf-8', { fatal: true }).decode(Uint8Array.from(n, c => c.charCodeAt(0))); } catch { return n; } };
const $ = id => document.getElementById(id), el = (t, txt) => { const e = document.createElement(t); if (txt != null) e.textContent = txt; return e; };
const plural = (n, w) => `${n} ${w}${n === 1 ? '' : 's'}`;
let table = null, url = null, run = 0;
const say = (m, bad) => { $('msg').textContent = m; $('msg').className = bad ? 'bad' : ''; };
const isForm = name => /\.(docx|docm|dotx|doc)$/i.test(name) && !/(^|\/)(~\$|\._|__MACOSX\/)/.test(name);

function show(total) {
  const { columns, rows, problems } = table; $('lists').replaceChildren(); $('preview').replaceChildren();
  $('done').textContent = `${rows.length} of ${plural(total, 'file')} in the table, ${plural(columns.length, 'field')}`;
  if (rows.length) {
    const t = el('table'), head = el('tr'), cols = columns.slice(0, 12); for (const c of ['File', ...cols]) head.append(el('th', c)); t.append(head);
    for (const r of rows.slice(0, 8)) { const tr = el('tr'); r.slice(0, cols.length + 1).forEach((v, i) => { const td = el('td', v === null ? 'not in this file' : v.length > 120 ? v.slice(0, 120) + '…' : v); if (v === null && i) td.className = 'mut'; tr.append(td); }); t.append(tr); }
    $('preview').append(t);
  }
  const more = [rows.length > 8 && plural(rows.length - 8, 'more file'), columns.length > 12 && plural(columns.length - 12, 'more field')].filter(Boolean); $('more').textContent = more.length ? `and ${more.join(' and ')} in the Excel file` : '';
  if (problems.length) {
    const d = el('details'), u = el('ul'); d.open = problems.length <= 15; d.append(el('summary', `Please check: ${problems.length}`), u);
    for (const p of problems.slice(0, 300)) u.append(el('li', p.file ? `${p.file}: ${p.text}` : p.text)); if (problems.length > 300) u.append(el('li', `and ${problems.length - 300} more in the Excel file`)); $('lists').append(d);
  }
  $('save').hidden = !rows.length; $('result').hidden = false;
}

async function read(files) {
  const mine = ++run; table = null; $('result').hidden = true; const docs = [], other = [];
  const one = (name, bytes) => { try { docs.push({ name, form: readForm(bytes) }); } catch (e) { docs.push({ name, error: e.message }); } };
  const zip = (label, bytes, depth) => {
    let z; try { z = unzipSync(bytes, { filter: x => { const n = fixName(x.name); if (/\/$/.test(n) || /(^|\/)(~\$|\._|__MACOSX\/|\.DS_Store)/.test(n)) return false; if (isForm(n) || (/\.zip$/i.test(n) && depth < 3)) return true; other.push(label + n); return false; } }); }
    catch { docs.push({ name: label.replace(/\/$/, '') || 'ZIP file', error: 'This ZIP file is damaged, or it has a password.' }); return; }
    for (const k of Object.keys(z).sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))) { const n = fixName(k); if (/\.zip$/i.test(n)) zip(label + n + '/', z[k], depth + 1); else one(label + n, z[k]); }
  };
  files = [...files].sort((a, b) => (a.webkitRelativePath || a.name).localeCompare(b.webkitRelativePath || b.name, undefined, { numeric: true }));
  if (!files.length) return say('');
  let n = 0, last = 0;
  for (const f of files) {
    const name = f.webkitRelativePath || f.name; n++;
    if (performance.now() - last > 100) { say(`Reading ${n} of ${files.length}…`); await new Promise(r => setTimeout(r)); if (mine !== run) return; last = performance.now(); }
    if (/\.zip$/i.test(name)) {
      let b; try { b = new Uint8Array(await f.arrayBuffer()); } catch { docs.push({ name, error: 'The browser could not read this file. Is it still there?' }); continue; } if (mine !== run) return; zip(files.length > 1 ? name + '/' : '', b, 1);
    } else if (isForm(name)) { let b; try { b = new Uint8Array(await f.arrayBuffer()); } catch { docs.push({ name, error: 'The browser could not read this file. Is it still there?' }); continue; } if (mine !== run) return; one(name, b); }
    else if (!/(^|\/)(~\$|\.)[^/]*$/.test(name)) other.push(name);
  }
  if (!docs.length) return say('I found no Word files (.docx) there.', true);
  try { table = makeTable(docs); } catch (e) { return say(e.message, true); }
  if (other.length) table.problems.push({ file: '', text: `Skipped, because not a Word document (.docx): ${other.slice(0, 50).join(', ')}${other.length > 50 ? ` and ${other.length - 50} more` : ''}` });
  say(table.rows.length ? '' : docs.every(d => d.error) ? 'I could not read any of these files. The reasons are listed here.' : 'None of these files has form fields with a name, so there is no table. See “What it reads” below.', true); show(docs.length);
}
for (const id of ['files', 'folder']) $(id).onclick = e => { e.target.value = ''; }; // choosing a corrected file again reads it again
$('files').onchange = e => read(e.target.files); $('folder').onchange = e => read(e.target.files);
for (const t of ['dragover', 'drop']) addEventListener(t, e => { e.preventDefault(); if (t === 'drop' && e.dataTransfer.files.length) read(e.dataTransfer.files); });
$('try').onclick = () => { const f = example(); fill($('files'), f); $('folder').value = ''; read(f); };
$('save').onclick = () => {
  try { if (url) URL.revokeObjectURL(url); url = URL.createObjectURL(new Blob([workbook(table)], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' })); const a = el('a'); a.href = url; a.download = 'word-forms.xlsx'; document.body.append(a); a.click(); a.remove(); }
  catch (e) { say('Sorry, that did not work: ' + e.message, true); }
};
