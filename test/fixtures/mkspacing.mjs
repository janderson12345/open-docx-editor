// Builds two fixtures of vertical spacing between plain paragraphs (features.mjs), each checked against Word:
// - spaces-lines.docx: 12pt Times New Roman lines at 1.08 (w:line="259"), between "X" lines, holding nothing but spaces:
//   an 18pt and a 12pt space, an 18pt space, two, an 18pt lowered space, all over a 12pt mark; and a 12pt space over an
//   18pt mark. Word makes each the mark's line (15pt apart, as the X lines; 21.75pt for the 18pt mark), not its
//   spaces': runs of only spaces don't size a line. (An 18pt space had made its line 22.35pt.)
//   Last, an 18pt no-break space over an 11pt mark: a letter to Word, an 18pt line (22.5pt at 1.08).
// - columns-empty-section.docx: two lines, then a continuous section in two columns holding only its empty
//   section-break paragraph, then two lines in one column again. Word gives that empty paragraph its line, as in one
//   column (the text after it 29.25pt under the line before, two lines; it had come up one, onto the empty paragraph's).
// - shadow-lines.docx: 15pt Times New Roman lines, single, between plain ones: with Word's preset outer shadow (w14:shadow,
//   4pt blur, 3pt at 45 degrees) on the run, from a paragraph style, and on an empty paragraph of that style; then an 8pt
//   blur on 10pt text; then a
//   line whose only shadowed run is a space. Word's PDFs: each shadowed line 2.7pt taller (3.6px), the 10pt one 4pt
//   (5.33px); they had none. The shadowed space's line: no taller (spaces don't size a line).
import '../setup.js';
import fs from 'fs';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { blankDocxBytes } from '../../src/index.js';

const F = '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman"/>';
const run = (sz, t, extra = '') => `<w:r><w:rPr>${F}<w:sz w:val="${sz}"/>${extra}</w:rPr><w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (mark, runs) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="259" w:lineRule="auto"/><w:rPr>${F}<w:sz w:val="${mark}"/></w:rPr></w:pPr>${runs}</w:p>`;
const sub = '<w:vertAlign w:val="subscript"/>';
const page = '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
const sect = (type, cols) => `<w:sectPr>${type ? '<w:type w:val="continuous"/>' : ''}${page}<w:cols w:space="720"${cols ? ` w:num="${cols}"` : ''}/></w:sectPr>`;

function make(name, body, last) {
  const files = unzipSync(blankDocxBytes());
  let doc = strFromU8(files['word/document.xml']);
  doc = doc.replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${body}${last}</w:body>`);
  files['word/document.xml'] = strToU8(doc);
  fs.writeFileSync(new URL(`./${name}`, import.meta.url), zipSync(files));
}

const X = para(24, run(24, 'X'));
const blanks = [
  para(24, run(36, ' ') + run(24, ' ')),
  para(24, run(36, ' ')),
  para(24, run(36, '  ')),
  para(24, run(36, ' ', sub)),
  para(36, run(24, ' ')),
  para(22, run(36, ' ')),
];
make('spaces-lines.docx', X + blanks.map((b) => b + X).join(''), sect(false, 0));

// A table in a 10pt table style (over 12pt text), its cells' paragraphs of no size of their own: one holding text, one a
// lone space. Both are the table style's 10pt line in Word; the space's had taken the paragraph style's 12pt.
const cellP = (t) => `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr><w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/></w:pPr><w:r><w:t xml:space="preserve">${t}</w:t></w:r></w:p></w:tc>`;
const sizedTable = `<w:tbl><w:tblPr><w:tblStyle w:val="SmallTable"/><w:tblW w:w="9000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid><w:tr>${cellP('Text in the cell')}${cellP(' ')}</w:tr></w:tbl>`;
const line = (t) => para(24, run(24, t));
const body = line('First line.')
  + `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="259" w:lineRule="auto"/>${sect(false, 0)}</w:pPr>${run(24, 'Last line of the first section.')}</w:p>`
  + `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="259" w:lineRule="auto"/>${sect(true, 2)}</w:pPr></w:p>`
  + line('After the empty columns section.') + line('One more line.');
make('columns-empty-section.docx', body, sect(true, 0));
{
  const files = unzipSync(blankDocxBytes());
  let doc = strFromU8(files['word/document.xml']);
  doc = doc.replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${line('Before the table.')}${sizedTable}${line('After the table.')}${sect(false, 0)}</w:body>`);
  files['word/document.xml'] = strToU8(doc);
  let styles = strFromU8(files['word/styles.xml']);
  styles = styles.replace('</w:styles>', '<w:style w:type="table" w:customStyle="1" w:styleId="SmallTable"><w:name w:val="Small Table"/><w:rPr><w:sz w:val="20"/></w:rPr><w:tblPr><w:tblCellMar><w:left w:w="108" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style></w:styles>');
  files['word/styles.xml'] = strToU8(styles);
  fs.writeFileSync(new URL('./spaces-table-style.docx', import.meta.url), zipSync(files));
}

const shadow = (blur, dist, dir) => `<w14:shadow w14:blurRad="${blur}" w14:dist="${dist}" w14:dir="${dir}" w14:sx="100000" w14:sy="100000" w14:kx="0" w14:ky="0" w14:algn="tl"><w14:srgbClr w14:val="000000"><w14:alpha w14:val="60000"/></w14:srgbClr></w14:shadow>`;
const preset = shadow(50800, 38100, 2700000);
const single = '<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>';
const sp = (sz, t, pStyle = '', rx = '') => `<w:p><w:pPr>${pStyle}${single}<w:rPr>${F}<w:sz w:val="${sz}"/></w:rPr></w:pPr>${t == null ? '' : `<w:r><w:rPr>${F}<w:sz w:val="${sz}"/>${rx}</w:rPr><w:t>${t}</w:t></w:r>`}</w:p>`;
const styled = '<w:pStyle w:val="Shadowed"/>';
const shBody = [
  sp(30, 'Plain'), sp(30, 'Plain'), sp(30, 'Shadow on the run', '', preset), sp(30, 'Plain'),
  sp(30, 'Shadow from the style', styled), sp(30, 'Plain'), sp(30, null, styled), sp(30, 'Plain'),
  sp(20, 'Small plain'), sp(20, 'Small with a wide blur', '', shadow(101600, 0, 0)), sp(20, 'Small plain'),
  `<w:p><w:pPr>${single}</w:pPr><w:r><w:rPr>${F}<w:sz w:val="30"/></w:rPr><w:t>Words and</w:t></w:r><w:r><w:rPr>${F}<w:sz w:val="30"/>${preset}</w:rPr><w:t xml:space="preserve"> </w:t></w:r><w:r><w:rPr>${F}<w:sz w:val="30"/></w:rPr><w:t>a shadowed space</w:t></w:r></w:p>`,
  sp(30, 'Plain'),
].join('');
{
  const files = unzipSync(blankDocxBytes());
  let doc = strFromU8(files['word/document.xml']);
  doc = doc.replace(/<w:body>[\s\S]*<\/w:body>/, `<w:body>${shBody}${sect(false, 0)}</w:body>`);
  if (!/xmlns:w14=/.test(doc)) doc = doc.replace(/<w:document\b/, '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"');
  files['word/document.xml'] = strToU8(doc);
  let styles = strFromU8(files['word/styles.xml']);
  if (!/xmlns:w14=/.test(styles)) styles = styles.replace(/<w:styles\b/, '<w:styles xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"');
  styles = styles.replace('</w:styles>', `<w:style w:type="paragraph" w:customStyle="1" w:styleId="Shadowed"><w:name w:val="Shadowed"/><w:basedOn w:val="Normal"/><w:rPr>${preset}</w:rPr></w:style></w:styles>`);
  files['word/styles.xml'] = strToU8(styles);
  fs.writeFileSync(new URL('./shadow-lines.docx', import.meta.url), zipSync(files));
}

// - checkbox-lines.docx: 8pt Arial lines at 1.15 (w:line="276"): a plain line, a line opening with a Segoe UI Symbol
//   check box (U+2610) and a tab, a plain line. The browser makes the box's line as tall as Word's, its baseline 1px
//   lower; Word's PDFs (generated in Word, 2026-12-02): the box line's baseline 15.52px under the line before, the line
//   after 14.88px under it (mixlines.js).
{
  const A = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/><w:sz w:val="16"/>';
  const S = '<w:rFonts w:ascii="Segoe UI Symbol" w:hAnsi="Segoe UI Symbol"/><w:sz w:val="16"/>';
  const p = (runs) => `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="276" w:lineRule="auto"/><w:rPr>${A}</w:rPr></w:pPr>${runs}</w:p>`;
  const r = (rpr, t) => `<w:r><w:rPr>${rpr}</w:rPr>${t}</w:r>`;
  const plain = (n) => p(r(A, `<w:t>Plain line ${n} Abcdefg</w:t>`));
  make('checkbox-lines.docx', plain(1) + p(r(S, '<w:t>☐</w:t>') + r(A, '<w:tab/><w:t>Line with a box Abcdefg</w:t>')) + plain(3), sect(false, 0));
}

// - fullname-fonts.docx: a line in Franklin Gothic Medium Cond and one in Arial Rounded MT Bold italic, fonts Edge finds
//   by their full name only (props.js localAlias). Where the computer hasn't got a face (Arial Rounded's italic anywhere,
//   both on Linux), its rule is taken out, not left failed in document.fonts.
{
  const p = (font, italic, t) => `<w:p><w:r><w:rPr><w:rFonts w:ascii="${font}" w:hAnsi="${font}"/>${italic ? '<w:i/>' : ''}</w:rPr><w:t>${t}</w:t></w:r></w:p>`;
  make('fullname-fonts.docx', p('Franklin Gothic Medium Cond', false, 'Franklin Gothic Medium Cond line') + p('Arial Rounded MT Bold', true, 'Arial Rounded MT Bold italic line'), sect(false, 0));
}
