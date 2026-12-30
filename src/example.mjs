// Three made-up, filled-in forms (Carla has replaced a field by typed text) for the button "Try it with an example"
import { zipSync, strToU8 } from 'fflate';
const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"', R = 'http://schemas.openxmlformats.org/', HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const t = s => `<w:r><w:t xml:space="preserve">${s}</w:t></w:r>`, text = (name, v) => `<w:p>${t(name + ': ')}<w:sdt><w:sdtPr><w:alias w:val="${name}"/><w:text/></w:sdtPr><w:sdtContent>${t(v)}</w:sdtContent></w:sdt></w:p>`;
const box = (name, on) => `<w:p><w:sdt><w:sdtPr><w:alias w:val="${name}"/><w14:checkbox><w14:checked w14:val="${on ? 1 : 0}"/></w14:checkbox></w:sdtPr><w:sdtContent>${t(on ? '☒' : '☐')}</w:sdtContent></w:sdt>${t(' ' + name)}</w:p>`;
const form = (name, day, people, veg, wish) => zipSync(Object.fromEntries(Object.entries({
  '[Content_Types].xml': `<Types xmlns="${R}package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`,
  '_rels/.rels': `<Relationships xmlns="${R}package/2006/relationships"><Relationship Id="rId1" Type="${R}officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`,
  'word/document.xml': `<w:document ${W}><w:body><w:p>${t('Registration for the summer party')}</w:p>${text('Name', name)}${text('Arrival', day)}${people ? text('Number of people', people) : `<w:p>${t('Number of people: 1')}</w:p>`}${box('Vegetarian', veg)}${text('Wishes', wish)}<w:sectPr/></w:body></w:document>`
}).map(([k, v]) => [k, strToU8(HEAD + v)])));
export const example = () => [['form Anna.docx', form('Anna', 'Friday', '2', true, 'A table in the shade')], ['form Ben.docx', form('Ben', 'Saturday', '4', false, '')], ['form Carla.docx', form('Carla', 'Friday', '', false, 'I can bring a guitar')]].map(([n, b]) => new File([b], n));
export const fill = (input, files) => { const d = new DataTransfer(); for (const f of files) d.items.add(f); input.files = d.files; }; // the page then shows the names like chosen files
