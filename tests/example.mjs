// The button "Try it with an example" in Chromium and Firefox: node tests/example.mjs
import pw from 'playwright';
let bad = 0; const is = (what, a, b) => { const ok = JSON.stringify(a) === JSON.stringify(b); bad += !ok; console.log(ok ? 'ok  ' : 'BAD ', what, ok ? '' : JSON.stringify(a)); };
for (const kind of ['chromium', 'firefox']) { const b = await pw[kind].launch(); for (const [file, done, look] of [['word-forms-to-excel.html', '3 of 3 files in the table, 5 fields', 'File Name Arrival Number of people Vegetarian Wishes form Anna.docx Anna Friday 2 Yes A table in the shade form Ben.docx Ben Saturday 4 No form Carla.docx Carla Friday not in this file No I can bring a guitar']]) {
  const p = await (await b.newContext({ viewport: { width: 360, height: 900 } })).newPage(), out = []; p.on('pageerror', e => out.push(e.message)); p.on('request', r => { if (!/^(file|blob|data):/.test(r.url())) out.push(r.url()); });
  await p.goto(new URL('../dist/' + file, import.meta.url).href); for (const round of [1, 2]) { await p.evaluate(() => { for (const id of ['done', 'preview']) document.getElementById(id).textContent = ''; }); await p.click('#try'); await p.waitForFunction(() => document.querySelector('#done').textContent && document.querySelector('#preview').textContent && [...document.querySelectorAll('#preview img')].every(i => i.complete), null, { timeout: 20000 }); is(`${kind} ${file} ${round}`, await p.textContent('#done'), done); }
  is('preview', (await p.innerText('#preview')).replace(/\s+/g, ' ').trim(), look); is('pictures load', await p.evaluate(() => [...document.querySelectorAll('#preview img')].every(i => i.naturalWidth)), true);
  const [d] = await Promise.all([p.waitForEvent('download'), p.click('#save')]); is('saved', !!d.suggestedFilename(), true); is('phone width', await p.evaluate(() => document.documentElement.scrollWidth <= innerWidth), true); is('no errors, no requests', out, []); }
  await b.close(); }
process.exit(bad ? 1 : 0);
