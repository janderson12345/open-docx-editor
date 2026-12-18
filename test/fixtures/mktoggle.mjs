// Builds test/fixtures/toggle-bold.docx: bold and italic as Word's toggle properties. Eighteen run setups (paragraph
// style on, off or based on one that is on; character style on, off or based on one; the run's own on or off) outside
// a table, in the first row and a body row of a table style whose first row is bold or italic, and of one whose whole
// table is bold with a first row set to off. Each run's text names its place: b|i, o (outside) or F/Wo (table style)
// with h (first row) or b (body), and the setup's number. TOGGLE_WORD, in features.mjs, holds which of them are bold
// or italic in Word's PDF of it.
import '../setup.js';
import fs from 'fs';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { blankDocxBytes } from '../../src/index.js';

const BORDERS = '<w:tblBorders>' + ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="4" w:space="0" w:color="000000"/>`).join('') + '</w:tblBorders>';
const pst = (id, rpr, based = 'Normal') => `<w:style w:type="paragraph" w:styleId="${id}"><w:name w:val="${id}"/>${based ? `<w:basedOn w:val="${based}"/>` : ''}<w:rPr>${rpr}</w:rPr></w:style>`;
const cst = (id, rpr, based) => `<w:style w:type="character" w:styleId="${id}"><w:name w:val="${id}"/>${based ? `<w:basedOn w:val="${based}"/>` : ''}<w:rPr>${rpr}</w:rPr></w:style>`;
const tst = (id, whole, first) => `<w:style w:type="table" w:styleId="${id}"><w:name w:val="${id}"/><w:tblPr>${BORDERS}</w:tblPr>${whole ? `<w:rPr>${whole}</w:rPr>` : ''}<w:tblStylePr w:type="firstRow"><w:rPr>${first}</w:rPr></w:tblStylePr></w:style>`;
const para = (text, { ps, cs, d = '' } = {}) => `<w:p>${ps ? `<w:pPr><w:pStyle w:val="${ps}"/></w:pPr>` : ''}<w:r>${cs || d ? `<w:rPr>${cs ? `<w:rStyle w:val="${cs}"/>` : ''}${d}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const table = (ts, rows) => `<w:tbl><w:tblPr><w:tblStyle w:val="${ts}"/><w:tblW w:w="0" w:type="auto"/><w:tblLook w:val="0420" w:firstRow="1" w:lastRow="0" w:firstColumn="0" w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${rows.map((p) => `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${p}</w:tc></w:tr>`).join('')}</w:tbl>`;

const styles = [];
const body = [];
for (const X of ['b', 'i']) {
  const on = `<w:${X}/>`, off = `<w:${X} w:val="0"/>`;
  const S = (id) => `${id}_${X}`;
  styles.push(pst(S('P'), on), pst(S('P2'), '', S('P')), pst(S('P3'), on, S('P')), pst(S('Poff'), off, S('P')), pst(S('Proot'), on, null),
    cst(S('C'), on), cst(S('Coff'), off), cst(S('C2'), on, S('C')), cst(S('C3'), '', S('C')),
    tst(S('TF'), '', on), tst(S('TWo'), on, off));
  const cases = [
    {}, { ps: S('P') }, { cs: S('C') }, { ps: S('P'), cs: S('C') }, { ps: S('P'), d: on }, { d: on }, { ps: S('P'), d: off },
    { cs: S('Coff') }, { ps: S('P2') }, { ps: S('P3') }, { ps: S('Poff') }, { ps: S('P'), cs: S('C2') }, { ps: S('P'), cs: S('C3') },
    { ps: S('P'), cs: S('C'), d: on }, { ps: S('Proot') }, { ps: S('P'), cs: S('Coff') }, { cs: S('C'), d: off }, { ps: S('P'), cs: S('C'), d: off },
  ];
  const n = (i) => String(i + 1).padStart(2, '0');
  cases.forEach((o, i) => body.push(para(`${X}o${n(i)} fox`, o)));
  for (const [ts, tag] of [[S('TF'), 'F'], [S('TWo'), 'Wo']]) {
    cases.forEach((o, i) => body.push(table(ts, [para(`${X}${tag}h${n(i)} fox`, o), para(`${X}${tag}b${n(i)} fox`, o)]), '<w:p/>'));
  }
}
const files = unzipSync(blankDocxBytes());
files['word/styles.xml'] = strToU8(strFromU8(files['word/styles.xml']).replace('</w:styles>', `${styles.join('')}</w:styles>`));
files['word/document.xml'] = strToU8(strFromU8(files['word/document.xml']).replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body.join('')}$1`));
fs.writeFileSync(new URL('./toggle-bold.docx', import.meta.url), zipSync(files));
