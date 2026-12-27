// The page in a browser: node tests/page.mjs ; BROWSER=firefox for Firefox, SHOT=file.png for a picture, MANY=500 for a large folder
import pw from 'playwright';
import fs from 'fs'; import os from 'os'; import path from 'path'; import { zipSync, unzipSync, strFromU8 } from 'fflate';
import { docx, sdt, box, legacy, p, r } from './build.mjs';
const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'forms-page-')); process.on('exit', () => fs.rmSync(dir, { recursive: true, force: true }));
const form = (name, city, ok, extra = '') => docx(p(r('Name: '), sdt({ title: 'Name', empty: !name }, r(name || 'Click or tap here to enter text.'))) + p(r('City: '), legacy('City', '<w:textInput/>', r(city))) + p(box({ title: 'Agreed' }, ok)) + extra);
const put = (n, b) => { const f = path.join(dir, n); fs.mkdirSync(path.dirname(f), { recursive: true }); fs.writeFileSync(f, b); return f; };
const files = [put('form 10.docx', form('Ann <b>', 'Köln', true)), put('form 2.docx', form('', '=1+1', false, p(sdt({}, r('no title here'))))), put('old.doc', new Uint8Array([0xd0, 0xcf, 0x11, 0xe0])), put('plain.docx', docx(p(r('x')))), put('~$rm 2.docx', new Uint8Array(3)), put('list.txt', 'x')];
const b = await pw[process.env.BROWSER || 'chromium'].launch(), page = await b.newPage({ viewport: { width: 820, height: 1000 } }), errors = []; page.on('pageerror', e => errors.push(e.message)); page.on('console', m => m.type() === 'error' && errors.push(m.text())); page.on('request', q => { if (!/^(file|blob|data):/.test(q.url())) errors.push(q.url()); });
let bad = 0; const is = (n, a, c) => { const ok = JSON.stringify(a) === JSON.stringify(c); if (!ok) bad++; console.log(ok ? 'ok  ' : 'FAIL', n, ok ? '' : JSON.stringify(a)); };
const done = () => page.waitForSelector('#result:not([hidden])'), cells = () => page.$$eval('#preview tr', t => t.map(x => [...x.children].map(c => c.textContent)));
await page.goto('file://' + path.resolve('dist/word-forms-to-excel.html'));
await page.setInputFiles('#files', files); await done();
is('heading', await page.textContent('#done'), '2 of 4 files in the table, 3 fields');
is('table, in the order of the numbers', await cells(), [['File', 'Name', 'City', 'Agreed'], ['form 2.docx', '', '=1+1', 'No'], ['form 10.docx', 'Ann <b>', 'Köln', 'Yes']]);
is('what to check', (await page.$$eval('#lists li', l => l.map(x => x.textContent.slice(0, 50)))), ['form 2.docx: 1 filled-in field without a name, not', 'old.doc: This is an old .doc file or it has a pass', 'plain.docx: No fields with a name in this file. No', '“Name” is empty in the table, because Word marked ', 'Skipped, because not a Word document (.docx): list']);
if (process.env.SHOT) await page.screenshot({ path: process.env.SHOT, fullPage: true });
const [dl] = await Promise.all([page.waitForEvent('download'), page.click('#save')]); is('file name', dl.suggestedFilename(), 'word-forms.xlsx');
const x = strFromU8(unzipSync(new Uint8Array(fs.readFileSync(await dl.path())))['xl/worksheets/sheet1.xml']); is('text stays text, never a formula', [x.includes('>=1+1<'), x.includes('<f>')], [true, false]);
await page.setInputFiles('#files', put('all.zip', zipSync({ 'a/one.docx': form('Z', 'Rome', true), '__MACOSX/a/._one.docx': new Uint8Array(5), 'a/note.txt': new Uint8Array(2), 'in.zip': zipSync({ 'M\u00c3\u00bcller.docx': form('Y', 'Ulm', false) }) }))); await page.waitForFunction(() => /^2 of 2/.test(document.getElementById('done').textContent)); is('ZIP, with another ZIP inside', (await cells()).slice(1), [['a/one.docx', 'Z', 'Rome', 'Yes'], ['in.zip/Müller.docx', 'Y', 'Ulm', 'No']]); is('other files in the ZIP', (await page.textContent('#lists')).includes('Skipped, because not a Word document (.docx): a/note.txt'), true);
await page.setInputFiles('#files', files[3]); await page.waitForFunction(() => /None of these/.test(document.getElementById('msg').textContent)); is('nothing to save', await page.isHidden('#save'), true);
await page.setInputFiles('#files', files[5]); await page.waitForFunction(() => /no Word files/.test(document.getElementById('msg').textContent)); is('no old result left', await page.isHidden('#result'), true);
const folder = path.join(dir, 'folder'); put('folder/sub/x.docx', form('F', 'Oslo', true)); if ((process.env.BROWSER || 'chromium') === 'chromium') { await page.setInputFiles('#folder', folder); await done(); is('folder', (await cells())[1], ['folder/sub/x.docx', 'F', 'Oslo', 'Yes']); }
if (process.env.MANY) { const many = Array.from({ length: +process.env.MANY }, (_, i) => put(`many/f${i}.docx`, form('N' + i, 'C' + i, i % 2 === 0))), t = Date.now(); await page.setInputFiles('#files', many); await page.waitForFunction(n => document.getElementById('done').textContent.startsWith(`${n} of ${n} `) && !document.getElementById('result').hidden, +process.env.MANY, { timeout: 120000 }); console.log('    ', many.length, 'files in', Date.now() - t, 'ms'); }
is('no errors, no requests', errors, []); await b.close(); process.exitCode = bad ? 1 : 0;
