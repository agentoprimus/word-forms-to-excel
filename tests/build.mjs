// Builds small .docx files from raw XML
import { zipSync, strToU8 } from 'fflate';
const NS = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" xmlns:v="urn:schemas-microsoft-com:vml"';
const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
export const x = s => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
export const r = t => `<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">${x(t)}</w:t></w:r>`;
export const p = (...c) => `<w:p><w:pPr><w:tabs><w:tab w:val="left" w:pos="720"/></w:tabs></w:pPr>${c.join('')}</w:p>`;
export const sdt = ({ title, tag, pr = '', empty }, content) => `<w:sdt><w:sdtPr>${title ? `<w:alias w:val="${x(title)}"/>` : ''}${tag ? `<w:tag w:val="${x(tag)}"/>` : ''}<w:id w:val="1"/>${empty ? '<w:showingPlcHdr/>' : ''}${pr}</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
export const box = (o, yes, shown = yes) => sdt({ ...o, pr: `<w14:checkbox><w14:checked w14:val="${yes ? 1 : 0}"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/><w14:uncheckedState w14:val="2610" w14:font="MS Gothic"/></w14:checkbox>` }, r(shown ? '☒' : '☐'));
export const legacy = (name, data, shown) => `<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="${x(name)}"/><w:enabled/>${data}</w:ffData></w:fldChar></w:r><w:r><w:instrText xml:space="preserve"> FORMTEXT INSTR </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${shown}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
export const plainField = (code, shown) => `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${r(shown)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
export function docx(body, { headers = [], main = 'word/document.xml', prefix = 'w', data, app } = {}) {
  let doc = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:document ${NS}><w:body>${body}<w:sectPr/></w:body></w:document>`; if (prefix !== 'w') doc = doc.replace(/(<\/?|\sxmlns:|\s)w:/g, `$1${prefix}:`).replace('xmlns:w=', `xmlns:${prefix}=`);
  const files = { '_rels/.rels': `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${REL}/officeDocument" Target="${main}"/></Relationships>`, [main]: doc };
  files[main.replace(/([^/]+)$/, '_rels/$1.rels')] = `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${headers.map((_, i) => `<Relationship Id="h${i}" Type="${REL}/header" Target="header${i}.xml"/>`).join('')}${data ? `<Relationship Id="d" Type="${REL}/customXml" Target="../customXml/item1.xml"/>` : ''}</Relationships>`;
  if (data) Object.assign(files, { 'customXml/item1.xml': data, 'customXml/_rels/item1.xml.rels': `<Relationships>\n<Relationship Id="p" Type="${REL}/customXmlProps" Target="itemProps1.xml"/>\n</Relationships>`, 'customXml/itemProps1.xml': '<ds:datastoreItem ds:itemID="{AB}" xmlns:ds="x"/>' });
  headers.forEach((h, i) => { files[`word/header${i}.xml`] = `<w:hdr ${NS}>${h}</w:hdr>`; });
  if (app) files['docProps/app.xml'] = `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>${app}</Application></Properties>`;
  const type = (part, kind) => `<Override PartName="/${part}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${kind}+xml"/>`; // LibreOffice needs this list
  files['[Content_Types].xml'] = `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>${type(main, 'document.main')}${headers.map((_, i) => type(`word/header${i}.xml`, 'header')).join('')}</Types>`;
  return zipSync(Object.fromEntries(Object.entries(files).map(([k, v]) => [k, strToU8(v)])));
}
