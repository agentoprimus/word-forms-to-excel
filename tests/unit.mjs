import { readForm, makeTable } from '../src/forms.mjs';
import { docx, sdt, box, legacy, plainField, p, r } from './build.mjs';
let n = 0, bad = 0;
const check = (name, got, want) => { n++; const g = JSON.stringify(got), w = JSON.stringify(want); if (g !== w) { bad++; console.log('FAIL', name, '\n  got ', g, '\n  want', w); } };
const ONE = /^This is only one file|^No other file has the same fields/; // checked on its own below
const table = (...bodies) => { const t = full(...bodies); t.problems = t.problems.filter(q => !ONE.test(q.text)); return t; };
const full = (...bodies) => makeTable(bodies.map((b, i) => { const name = `f${i + 1}`; try { return { name, form: readForm(b instanceof Uint8Array ? b : docx(b)) }; } catch (e) { return { name, error: e.message }; } }));
const one = body => { const t = table(body); return [t.columns, t.rows[0]?.slice(1), t.problems.length]; };
const T = (title, text, more = {}) => sdt({ title, ...more }, r(text));

check('title and tag', one(p(T('Name', 'Ann'), r(' text '), sdt({ tag: 'age' }, r('7')))), [['Name', 'age'], ['Ann', '7'], 0]);
check('block, cell and row controls', one(sdt({ title: 'Block' }, p(r('a')) + p(r('b'))) + `<w:tbl><w:tr>${sdt({ title: 'Cell' }, `<w:tc>${p(r('c'))}</w:tc>`)}</w:tr></w:tbl>`), [['Block', 'Cell'], ['a\nb', 'c'], 0]);
check('text in several runs, tab, line break, special hyphen', one(p(sdt({ title: 'A' }, r('x') + r('y') + '<w:r><w:tab/><w:t>1</w:t><w:br/><w:t>2</w:t><w:noBreakHyphen/><w:t>3</w:t></w:r>'))), [['A'], ['xy\t1\n2-3'], 0]);
check('untouched placeholder', one(p(sdt({ title: 'A', empty: true }, r('Click or tap here to enter text.')))), [['A'], [''], 1]);
check('placeholder switched off', one(p(sdt({ title: 'A', pr: '<w:showingPlcHdr w:val="0"/>' }, r('x')))), [['A'], ['x'], 0]);
check('boxes', one(p(box({ title: 'Y' }, true), box({ title: 'N' }, false))), [['Y', 'N'], ['Yes', 'No'], 0]);
check('box that looks different from what is stored', one(p(box({ title: 'Y' }, true, false))), [['Y'], [''], 1]);
const list = '<w:dropDownList><w:listItem w:displayText="Choose an item." w:value=""/><w:listItem w:displayText="Red" w:value="r1"/></w:dropDownList>';
check('list shows its text', one(p(sdt({ title: 'L', pr: list }, r('Red')))), [['L'], ['Red'], 0]);
check('list left on "choose"', one(p(sdt({ title: 'L', pr: list }, r('Choose an item.')))), [['L'], [''], 0]);
check('date as shown', one(p(sdt({ title: 'D', pr: '<w:date w:fullDate="2026-12-27T00:00:00Z"><w:dateFormat w:val="d/M/yyyy"/></w:date>' }, r('27/12/2026')))), [['D'], ['27/12/2026'], 0]);
check('legacy text', one(p(legacy('Text1', '<w:textInput/>', r('Ann') + r(' B')))), [['Text1'], ['Ann B'], 0]);
check('legacy empty', one(p(legacy('Text1', '<w:textInput/>', r('\u2002\u2002\u2002\u2002\u2002')))), [['Text1'], [''], 0]);
check('legacy over two paragraphs', one(`<w:p>${legacy('T', '<w:textInput/>', r('a') + '</w:p><w:p>' + r('b'))}</w:p>`), [['T'], ['a\nb'], 0]);
check('legacy boxes', one(p(legacy('A', '<w:checkBox><w:default w:val="0"/><w:checked/></w:checkBox>', ''), legacy('B', '<w:checkBox><w:default w:val="1"/><w:checked w:val="0"/></w:checkBox>', ''), legacy('C', '<w:checkBox><w:default w:val="1"/></w:checkBox>', ''))), [['A', 'B', 'C'], ['Yes', 'No', 'Yes'], 0]);
const dd = more => `<w:ddList>${more}<w:listEntry w:val="one"/><w:listEntry w:val="two"/></w:ddList>`;
check('legacy lists', one(p(legacy('A', dd('<w:result w:val="1"/>'), ''), legacy('B', dd(''), ''), legacy('C', dd('<w:result w:val="9"/>'), ''))), [['A', 'B', 'C'], ['two', 'one', ''], 1]);
check('link inside a field', one(p(sdt({ title: 'Mail' }, plainField('HYPERLINK "mailto:a@b.c"', 'a@b.c')))), [['Mail'], ['a@b.c'], 0]);
check('field inside a field', one(sdt({ title: 'Outer' }, p(T('In 1', 'a')) + p(T('In 2', 'b')))), [['In 1', 'In 2'], ['a', 'b'], 0]);
check('text of its own around an inner field stays', one(sdt({ title: 'Outer' }, p(r('own'), T('In', 'a')))), [['In', 'Outer'], ['a', 'own'], 0]);
check('unnamed inside named', one(p(sdt({ title: 'Outer' }, r('a ') + sdt({}, r('b'))))), [['Outer'], ['a b'], 0]);
check('untouched prompt inside a named field', one(p(sdt({ title: 'Outer' }, r('Phone: ') + sdt({ empty: true }, r('[Type your number]')) + r(' end')))), [['Outer'], ['Phone:  end'], 0]);
check('named field inside an untouched prompt', one(sdt({ title: 'Outer' }, p(sdt({ empty: true }, r('[Type]') + T('In', 'a'))))), [['In'], ['a'], 0]);
check('very deep file', table('<w:tbl><w:tr><w:tc>'.repeat(20000) + '</w:tc></w:tr></w:tbl>'.repeat(20000)).problems.length, 1);
check('without a name', (t => [t.columns, t.problems])(table(p(T('A', '1'), sdt({}, r('lost?')), sdt({ empty: true }, r('Click'))))), [['A'], [{ file: 'f1', text: '1 filled-in field without a name, not in the table: “lost?”' }]]);
const LO = 'LibreOffice/26.2.7.3$Linux_AARCH64 LibreOffice_project/620$Build-3', loNotes = (body, app) => table(docx(body, { app })).problems.filter(q => /LibreOffice/.test(q.text)).map(q => q.text.slice(0, 60));
check('saved with LibreOffice: control', loNotes(p(T('A', '1')) + p(r('second paragraph')), LO), ['Saved with LibreOffice. If an answer has several paragraphs,']);
check('saved with LibreOffice: renamed legacy fields', loNotes(p(legacy('Text1', '<w:textInput/>', r('a'))) + p(legacy('Text1 Copy 2', '<w:textInput/>', r('b'))), LO), ['Saved with LibreOffice. It gives fields with the same name n']);
check('saved with LibreOffice: nothing to say', loNotes(p(legacy('Text1', '<w:textInput/>', r('a'))), LO), []);
check('saved with Word: no LibreOffice note', loNotes(p(T('A', '1')) + p(r('second paragraph')), 'Microsoft Office Word'), []);
check('same title, same text (header and body)', (t => [t.rows, t.problems])(table(docx(p(T('A', '1')), { headers: [p(T('A', '1')), p(T('A', '1'))] }))), [[['f1', '1']], [{ file: 'f1', text: 'In this file several times with the same content, so only once in the table: “A”' }]]);
check('same title, other text', one(p(T('A', '1'), T('A', '2'))), [['A'], ['1 | 2'], 1]);
check('same title, one empty', one(p(T('A', '1'), sdt({ title: 'A', empty: true }, r('Click')))), [['A'], ['1 | (empty)'], 2]);
check('same title, other tags', one(p(T('Date', '1', { tag: 'start' }), T('Date', '2', { tag: 'end' }))), [['Date (start)', 'Date (end)'], ['1', '2'], 1]);
check('repeating section', one(sdt({ title: 'Items', pr: '<w15:repeatingSection/>' }, sdt({ pr: '<w15:repeatingSectionItem/>' }, p(T('Item', 'a'))) + sdt({ pr: '<w15:repeatingSectionItem/>' }, p(T('Item', 'b'))))), [['Item'], ['a | b'], 1]);
check('text box stored twice', one(p(`<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><wps:txbx><w:txbxContent>${p(T('A', '1'))}</w:txbxContent></wps:txbx></w:drawing></mc:Choice><mc:Fallback><w:pict><v:textbox><w:txbxContent>${p(T('A', '1'))}</w:txbxContent></v:textbox></w:pict></mc:Fallback></mc:AlternateContent></w:r>`)), [['A'], ['1'], 0]);
check('tracked changes', one(p(sdt({ title: 'A' }, '<w:del><w:r><w:delText>old</w:delText></w:r></w:del><w:ins>' + r('new') + '</w:ins>'))), [['A'], ['new'], 1]);
check('picture', one(p(sdt({ title: 'Sign', pr: '<w:picture/>' }, '<w:r><w:drawing><a:blip r:embed="rId5"/></w:drawing></w:r>'))), [['Sign'], ['[picture]'], 0]);
check('table of contents is no field', one(sdt({ pr: '<w:docPartObj/>' }, p(r('Contents'))) + p(T('A', '1'))), [['A'], ['1'], 0]);
const bound = (path, text) => sdt({ title: 'A' + path.length, pr: `<w:dataBinding w:prefixMappings="xmlns:n='u'" w:xpath="${path}" w:storeItemID="{ab}"/>` }, r(text));
check('linked to data in the file', (t => t.problems.map(q => q.text.slice(0, 62)))(table(docx(p(bound('/n:a[1]/n:b[2]', 'two'), bound('/n:a[1]/@id', 'old'), bound('/n:a[1]/n:nothing[1]', 'x')), { data: '<a xmlns="u" id="new"><b>one</b><b>two</b></a>' }))), ['“A11” shows “old”, but the data stored in the file says “new”.']);
check('letters', one(p(T('Größe & <b>', 'ż "ą" 日本 😀 &amp;'))), [['Größe & <b>'], ['ż "ą" 日本 😀 &amp;'], 0]);
check('other prefix, other main file', (t => t.rows)(table(docx(p(T('A', '1')), { prefix: 'ns0' }), docx(p(T('A', '2')), { main: 'word/document2.xml' }))), [['f1', '1'], ['f2', '2']]);
check('reordered, renamed, missing, new', (t => [t.columns, t.rows, t.problems.map(q => q.text)])(table(p(T('A', '1a'), T('B', '1b'), T('C', '1c')), p(T('C', '2c'), T('A', '2a'), T('B', '2b')), p(T('A', '3a'), T('b', '3b'), T('C', '3c'), T('New', '3n')))),
  [['A', 'b', 'B', 'C', 'New'], [['f1', '1a', null, '1b', '1c', null], ['f2', '2a', null, '2b', '2c', null], ['f3', '3a', '3b', null, '3c', '3n']], ['“b” is in 1 of 3 files. Only in: f3', '“B” is in 2 of 3 files. Not in: f3', '“New” is in 1 of 3 files. Only in: f3']]);
check('not usable', (t => [t.rows, t.problems.map(q => q.text.slice(0, 32))])(table(p(r('no fields')), new Uint8Array([0xd0, 0xcf, 0x11, 0xe0]), new Uint8Array([1, 2, 3]), docx('<w:p>'))), [[], ['No fields with a name in this fi', 'This is an old .doc file or it h', 'This is not a Word file (.docx),', 'This Word file is damaged. Not i']]);

// Findings of the outside review
const texts = (...b) => table(...b).problems.map(q => (q.file ? q.file + ': ' : '') + q.text), has = (list, part) => list.some(t => t.includes(part));
check('unnamed "No"', has(texts(p(T('A', '1'), sdt({}, r('No')), legacy('', '<w:textInput/>', r('No')))), '2 filled-in fields without a name, not in the table: “No”, “No”'), true);
check('unnamed empty box stays quiet', texts(p(T('A', '1'), box({}, false))), []);
const marked = (...t) => texts(...t.map(t => p(sdt({ title: 'A', empty: true }, r(t)))));
const EMPTY = '“A” is empty in the table, because Word marked it as not filled in. But the text there may be an answer: ';
check('marked as empty but filled in', marked('Click here', 'Click here', 'John'), [EMPTY + '“Click here” (2 files: f1, f2), “John” (f3)']);
check('the same answer in several files', marked('Click here', 'Yes', 'Click here', 'Yes', 'Click here'), [EMPTY + '“Click here” (3 files: f1, f3, f5), “Yes” (2 files: f2, f4)']);
check('nobody knows the prompt', marked('Click here', 'Yes'), [EMPTY + '“Click here” (f1), “Yes” (f2)']);
const beside = (t, before = 'Name: ') => p(r(before), sdt({ title: 'A', empty: true }, r('Click here')), r(t)) + p(r('Yes or No')) + p(r('No'));
const DIFFERENT = 'The text outside the fields is not the same in all files, after “A”. Has somebody typed an answer there? ';
check('answer next to the field', texts(beside(''), beside(' '), beside(' John Smith')), [DIFFERENT + 'nothing (2 files: f1, f2), “John Smith” (f3)']);
check('most people type next to the field', texts(beside('Yes'), beside('Yes'), beside('')), [DIFFERENT + '“Yes” (2 files: f1, f2), nothing (f3)']);
check('two files', texts(beside('Yes'), beside('')).length, 1);
check('the answer is also a label', texts(beside('No'), beside(''), beside('')), [DIFFERENT + 'nothing (2 files: f2, f3), “No” (f1)']);
check('one file', full(beside('Yes')).problems.some(q => q.text.startsWith('This is only one file')), true);
check('protected by a group', texts(...['', '', 'Yes'].map(t => sdt({ pr: '<w:group/>' }, beside(t)))), [DIFFERENT + 'nothing (2 files: f1, f2), “Yes” (f3)']);
const other = t => p(r('City: '), T('B', '1'), r(t)) + p(T('C', '2'));
check('two kinds of forms', texts(beside(''), other(''), beside(''), other(' BERLIN')).filter(t => t.includes('outside')), [DIFFERENT.replace('“A”', '“B”') + 'nothing (f2), “BERLIN” (f4)']);
const cell = t => `<w:tbl><w:tr><w:tc>${p(T('A', '1'))}</w:tc><w:tc>${p(r(t))}</w:tc></w:tr></w:tbl>` + p(T('B', '1')) + p(T('C', '1'));
check('answer in the next cell', texts(cell(''), cell(''), cell('here')), [DIFFERENT + 'nothing (2 files: f1, f2), “here” (f3)']);
const three = b => p(r('First '), T('A', '1')) + p(r('Second '), b) + p(r('Third '), T('C', '3')) + p(T('D', '4'));
check('answer instead of a deleted field', has(texts(three(T('B', '2')), three(T('B', '2')), three(r('typed'))), 'after “A”. Has somebody typed an answer there? “Second” (2 files: f1, f2), “Second typed / Third” (f3)'), true);
const strike = t => `<w:r><w:rPr><w:strike/></w:rPr><w:t>${t}</w:t></w:r>`, choice = (...c) => p(T('A', '1')) + p(...c);
check('answer by striking out', texts(choice(r('Yes / No')), choice(r('Yes / '), strike('No'))), [DIFFERENT + '“Yes / No” (f1), “Yes / [struck out: No]” (f2)']);
check('struck out in a field', one(p(sdt({ title: 'A' }, r('Yes ') + strike('No')))), [['A'], ['Yes No'], 1]);
const ending = p(T('B', '1')) + p(T('C', '1'));
check('text after a field that only one file has', has(texts(p(T('A', '1')) + ending, p(T('A', '1')) + ending, p(T('A', '1')) + ending + p(T('A', '2'), r(' BERLIN'))), 'f3: Text outside the fields at a place that only this file has, after “A”: “BERLIN”'), true);
check('damaged old field', has(texts(p(T('A', '1')) + p('<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="T"/></w:ffData></w:fldChar></w:r>' + r('text') + '<w:r><w:fldChar w:fldCharType="end"/></w:r>')), 'The field “T” is damaged'), true);
check('100 normal forms with a name in the header and a page number', texts(...Array.from({ length: 100 }, (_, i) => docx(p(r('Name: '), T('A', 'n' + i)) + p(plainField('PAGE', String(i))) + p(r('Thank you')), { headers: [p(T('A', 'n' + i))] }))).map(t => t.slice(0, 101)), ['100 files: In this file several times with the same content, so only once in the table: “A” Files: f1']);
const rowOf = (n, a) => p(T('Name', n), T('Age', a));
check('copied rows with an equal value', (t => [t.rows[0].slice(1), t.problems.length])(table(rowOf('Ann', '8') + rowOf('Bob', '8'))), [['Ann | Bob', '8 | 8'], 2]);
const item = t => sdt({ pr: '<w15:repeatingSectionItem/>' }, t);
check('repeating section with equal values', table(sdt({ title: 'S', pr: '<w15:repeatingSection/>' }, item(rowOf('Ann', '8')) + item(rowOf('Ann', '8')))).rows[0].slice(1), ['Ann | Ann', '8 | 8']);
check('equal copies in the body are mentioned', texts(p(T('A', '1')) + p(T('A', '1'))), ['f1: In this file several times with the same content, so only once in the table: “A”']);
const long = 'label '.repeat(100);
check('group around the form', texts(sdt({ pr: '<w:group/>' }, p(r(long)) + p(T('A', '1'), sdt({}, r('answer'))))), ['f1: 1 filled-in field without a name, not in the table: “answer”']);
check('unnamed control around the form', has(texts(sdt({}, p(r(long)) + p(T('A', '1'), sdt({}, r('answer'))))), '“answer”'), true);
const wing = (code, yes, font = 'Wingdings') => sdt({ title: 'B', pr: `<w14:checkbox><w14:checked w14:val="${yes ? 1 : 0}"/><w14:checkedState w14:val="00FE" w14:font="Wingdings"/><w14:uncheckedState w14:val="00A8" w14:font="Wingdings"/></w14:checkbox>` }, `<w:r><w:sym w:font="${font}" w:char="${code}"/></w:r>`);
check('boxes with symbols', [wing('F0FE', true), wing('F0A8', false), wing('F0FE', false), wing('F0A8', true), wing('F052', false, 'Wingdings 2')].map(b => { const t = table(p(b)); return [t.rows[0][1], t.problems.length]; }), [['Yes', 0], ['No', 0], ['', 1], ['', 1], ['', 1]]);
check('X typed over a box', (t => [t.rows[0][1], t.problems.length])(table(p(sdt({ title: 'B', pr: '<w14:checkbox><w14:checked w14:val="0"/></w14:checkbox>' }, r('X'))))), ['', 1]);
check('damaged code of a box', table(p(sdt({ title: 'B', pr: '<w14:checkbox><w14:checked/><w14:checkedState w14:val="zz"/></w14:checkbox>' }, r('☒')))).rows[0][1], 'Yes');
check('ink signature', one(p(sdt({ title: 'Sign' }, '<w:r><w:contentPart r:id="rId9"/></w:r>'))), [['Sign'], ['[picture]'], 0]);
check('unnamed box inside a named field', one(p(sdt({ title: 'Fruit' }, box({}, true) + r(' apples ') + box({}, false) + r(' pears')))), [['Fruit'], ['☒ apples ☐ pears'], 0]);
check('hidden text', one(p(sdt({ title: 'A' }, r('x') + '<w:r><w:rPr><w:vanish/></w:rPr><w:t>secret</w:t></w:r>'))), [['A'], ['x'], 1]);
check('condition inside a field', one(p(sdt({ title: 'A' }, `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> IF </w:instrText></w:r>${plainField('REF x', 'inner')}<w:r><w:fldChar w:fldCharType="separate"/></w:r>${r('B')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`))), [['A'], ['B'], 0]);
check('reading help above text', one(p(sdt({ title: 'A' }, `<w:r><w:ruby><w:rt>${r('かん')}</w:rt><w:rubyBase>${r('漢')}</w:rubyBase></w:ruby></w:r>`))), [['A'], ['漢'], 0]);
check('text field without data', has(texts(p(T('A', '1'), plainField('FORMTEXT', 'lost?'))), '“lost?”'), true);
check('simple field', one(p('<w:fldSimple w:instr=" FORMTEXT "><w:ffData><w:name w:val="S"/><w:textInput/></w:ffData>' + r('v') + '</w:fldSimple>')), [['S'], ['v'], 0]);
check('a field called File', table(p(T('File', 'x'))).columns, ['File (2)']);
const dated = (full, data) => table(docx(p(sdt({ title: 'D', pr: `<w:dataBinding w:xpath="/a[1]" w:storeItemID="{AB}"/><w:date w:fullDate="${full}T00:00:00Z"/>` }, r('1/2/26'))), { data: `<a>${data}</a>` })).problems.length;
check('linked dates', [dated('2026-02-01', '2026-02-01'), dated('2026-02-01', '2026-02-01T00:00:00'), dated('2026-02-01', '2026'), dated('2026-02-01', '2025-01-01'), dated('2026-02-01', '')], [0, 0, 0, 1, 1]);
const timed = (name, body) => { const t = Date.now(); table(...(Array.isArray(body) ? body : [body])); const ms = Date.now() - t; check(`${name} (${ms} ms)`, ms < 10000, true); };
timed('many spaces', p(T('A', 'a' + ' '.repeat(200000) + 'b'))); timed('long attribute', `<w:p ${'a'.repeat(200000)}></w:p>`); timed('fields without an end', p('<w:r><w:fldChar w:fldCharType="begin"/></w:r>'.repeat(20000)));
timed('2,000 files with fields of their own', Array.from({ length: 2000 }, (_, i) => p(...Array.from({ length: 8 }, (_, k) => T(`F${i}-${k}`, 'x')))));

// Random forms: every field holds a word of its own. It must be exactly once in the result, in the right column.
let seed = 1; const rnd = k => (seed = (seed * 48271) % 2147483647) % k;
const names = ['Name', 'Date', 'City', 'Phone', 'Reason'], kinds = ['c', 'c', 'c', 'l', 'u', 'nest', 'dup', 'cell', 'box'];
let cases = 0;
for (let i = 0; i < 3000; i++) {
  const docs = [], want = [];
  for (let d = 0; d < 1 + rnd(4); d++) {
    let body = '', w = 0; const mine = [];
    for (let f = 0; f < 1 + rnd(7); f++) {
      const name = names[rnd(5)] + (rnd(3) ? '' : rnd(3)), tag = rnd(3) ? '' : 't' + rnd(2), word = `d${d}w${w++}w`, k = kinds[rnd(9)], title = rnd(6) || !tag ? name : '';
      const c = (t, s, more) => sdt({ title: t, tag, ...more }, s); mine.push([word, k === 'u' ? null : k === 'l' ? 'l:' + name : 'c:' + title + ':' + tag]);
      if (k === 'l') body += p(r('label '), legacy(name, '<w:textInput/>', r(word)));
      else if (k === 'u') body += p(sdt({}, r(word)));
      else if (k === 'nest') { const inner = `d${d}w${w++}w`; mine.push([inner, 'c:Inner' + rnd(2) + ':']); body += c(title, p(r(word)) + p(sdt({ title: mine.at(-1)[1].slice(2, -1) }, r(inner)))); }
      else if (k === 'dup') body += c(title, p(r(word))) + c(title, p(r(word)));
      else if (k === 'cell') body += `<w:tbl><w:tr>${c(title, `<w:tc>${p(r(word))}</w:tc>`)}<w:tc>${p(r('x'))}</w:tc></w:tr></w:tbl>`;
      else if (k === 'box') body += `<w:p>${c(title, r(word))}${box({ title: 'Box' }, true)}</w:p>`;
      else body += p(c(title, r(word.slice(0, 2)) + r(word.slice(2))));
    }
    docs.push(body); want.push(mine);
  }
  const forms = docs.map((b, d) => ({ name: 'f' + d, form: readForm(docx(b)) })), t = makeTable(forms), order = []; cases++;
  for (const f of forms) for (const g of f.form.fields) if (!order.includes(g.key)) order.push(g.key);
  want.forEach((mine, d) => {
    const row = t.rows.find(q => q[0] === 'f' + d), listed = t.problems.filter(q => q.file === 'f' + d).map(q => q.text).join('\n'), own = new Map(forms[d].form.fields.map(g => [g.key, g]));
    for (const [word, where] of mine) {
      const cells = (row || []).map((v, c) => [v, c]).filter(([v]) => (v || '').includes(word));
      if (where === null) { if (cells.length || !listed.includes(word)) { bad++; console.log('LOST', word, docs[d].slice(0, 300)); } continue; }
      const [kind, title, tag = ''] = where.split(':'), head = t.columns[cells[0]?.[1] - 1] || '', key = kind === 'l' ? `legacy\0\0${title}` : `control\0${tag}\0${title}`;
      const right = head === (title || tag) || head.startsWith((title || tag) + ' (');
      if (cells.length !== 1 || !right || !own.get(key)?.values.some(v => v.includes(word))) { bad++; if (bad < 6) console.log('WRONG', word, where, cells, t.columns); }
      if ((cells[0]?.[0] || '').split(word).length > 2 && !listed.includes('All of it is in one cell')) { bad++; console.log('TWICE', word); }
    }
  });
}
console.log(`${n} checks and ${cases} random sets of forms, ${bad} wrong`); process.exit(bad ? 1 : 0);
