// node tests/book.mjs LIST OUT.xlsx OUT.json: a workbook from many files, and the same table as JSON for tests/book.py
import fs from 'fs'; import path from 'path'; import { readForm, makeTable } from '../src/forms.mjs'; import { workbook } from '../src/xlsx.mjs';
const docs = fs.readFileSync(process.argv[2], 'utf8').split('\n').filter(Boolean).map(f => { const name = path.basename(f); try { return { name, form: readForm(new Uint8Array(fs.readFileSync(f))) }; } catch (e) { return { name, error: e.message }; } });
const t = makeTable(docs); fs.writeFileSync(process.argv[3], workbook(t)); fs.writeFileSync(process.argv[4], JSON.stringify(t)); console.log(t.rows.length, 'rows', t.columns.length, 'columns', t.problems.length, 'problems');
