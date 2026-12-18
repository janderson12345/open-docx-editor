// Builds test/fixtures/float-wrap-left.docx: text beside a floating table placed from the page (tblpX 5371, 237px
// wide, on a page of 0.7in margins), more room on its left than on its right, the paragraph after it in the file:
// Word sets the paragraph's words on the table's left, up to its left side less leftFromText (each line then going on
// from its right side plus rightFromText), the spaces at a line's end hanging past that (its PDFs of the documents
// built with `--word <folder>`: fw-probe, 30 words beside tables of leftFromText 0, 180 and 720tw; fw-edge-*, a last
// word growing an "i" at a time across that side, with no space after it and with two, the same lines either way).
// And test/fixtures/float-wrap-below.docx: the paragraph after the one such a table is anchored to, beside the table's
// last px when its tblpY puts it that far down (fw-bottom).
// usage: node test/fixtures/mkfloatwrap.mjs [--word <out folder>]
import '../setup.js';
import fs from 'fs';
import path from 'path';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { blankDocxBytes } from '../../src/index.js';

const rpr = '<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri"/><w:sz w:val="22"/></w:rPr>';
const run = (t) => `<w:r>${rpr}<w:t xml:space="preserve">${t}</w:t></w:r>`;
const para = (content = '', ppr = '') => `<w:p><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/>${ppr}${rpr}</w:pPr>${content}</w:p>`;
const table = ({ x = 5371, y = 36, lft = 180, rft = 180, w = 3557, label = 'Floating cell text', h = 250, rule = '' }) => '<w:tbl><w:tblPr>'
  + `<w:tblpPr w:leftFromText="${lft}" w:rightFromText="${rft}" w:vertAnchor="text" w:horzAnchor="page" w:tblpX="${x}" w:tblpY="${y}"/>`
  + '<w:tblW w:w="0" w:type="auto"/><w:tblInd w:w="0" w:type="dxa"/>'
  + '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:left w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:bottom w:val="single" w:sz="4" w:space="0" w:color="000000"/><w:right w:val="single" w:sz="4" w:space="0" w:color="000000"/></w:tblBorders>'
  + `<w:tblLook w:val="04A0"/></w:tblPr><w:tblGrid><w:gridCol w:w="${w}"/></w:tblGrid>`
  + `<w:tr><w:trPr><w:trHeight w:val="${h}"${rule ? ` w:hRule="${rule}"` : ''}/></w:trPr><w:tc><w:tcPr><w:tcW w:w="${w}" w:type="dxa"/></w:tcPr>${para(run(label))}</w:tc></w:tr></w:tbl>`;
const gap = para() + para() + para();
/** A case: a floating table, then the paragraph beside it, then room. */
const kase = (t, text, ppr = '') => table(t) + para(run(text), ppr) + gap;
const words = (n) => Array.from({ length: n }, (_, i) => `w${String(i + 1).padStart(2, '0')}`).join(' ');

function build(file, body) {
  const files = unzipSync(blankDocxBytes());
  let doc = strFromU8(files['word/document.xml']);
  let sect = doc.slice(doc.lastIndexOf('<w:sectPr'));
  sect = sect.replace(/<w:pgMar\b[^>]*\/>/, '<w:pgMar w:top="1440" w:right="1008" w:bottom="1440" w:left="1008" w:header="720" w:footer="720" w:gutter="0"/>');
  doc = doc.slice(0, doc.lastIndexOf('<w:sectPr')).replace(/<w:body>[\s\S]*$/, `<w:body>${body}`) + sect;
  files['word/document.xml'] = strToU8(doc);
  fs.writeFileSync(file, zipSync(files));
}

const at = process.argv.indexOf('--word');
if (at < 0) {
  // In Word's prints: "mmmii" ends at 338.4px, inside the room's side at 338.9 (the table's left at 350.9, less 12px),
  // two spaces after it or none; "mmmiii", 341.8, goes past the table; with leftFromText 720 "mmiii" ends at 301.5,
  // inside 302.9.
  build(new URL('./float-wrap-left.docx', import.meta.url), [
    kase({}, `${words(8)} mmmii  `),
    kase({}, `${words(8)} mmmiii`),
    kase({ lft: 720 }, `${words(7)} mmiii`),
  ].join(''));
  // In Word's prints the second paragraph's top (18px down) is beside rows of 232tw at tblpY 36tw and of 170tw at
  // 90tw, under ones of 200tw and 160tw.
  build(new URL('./float-wrap-below.docx', import.meta.url), [[36, 232], [36, 200], [90, 170], [90, 160]]
    .map(([y, h]) => table({ y, h, rule: 'exact' }) + para(run(`Label y${y} h${h}`)) + para(run(words(30))) + gap).join(''));
} else {
  const out = process.argv[at + 1];
  fs.mkdirSync(out, { recursive: true });
  const label = 'Buyer (Choose from Drop Down):';
  build(path.join(out, 'fw-probe.docx'), [
    kase({}, words(30)),
    kase({ lft: 0, rft: 0 }, words(30)),
    kase({ lft: 720, rft: 180 }, words(30)),
    kase({ lft: 180, rft: 720 }, words(30)),
    kase({}, `${label}  `, '<w:ind w:left="360"/>'),
    kase({}, `${label}`, '<w:ind w:left="360"/>'),
  ].join(''));
  // fw-bottom: the paragraph after the one a table is anchored to, its top 268.6tw down, beside the table's last
  // few px or not: tblpY 0, 36 and 90tw, the row of an exact height either side of that.
  const bottom = [[0, [240, 260, 270, 280, 300]], [36, [200, 220, 232, 240, 260]], [90, [160, 170, 180, 190, 200]]]
    .flatMap(([y, hs]) => hs.map((h) => table({ y, h, rule: 'exact' }) + para(run(`Label y${y} h${h}`)) + para(run(words(30))) + gap));
  build(path.join(out, 'fw-bottom.docx'), bottom.join(''));
  for (const [lft, n, stem] of [[0, 8, 'mmm'], [180, 8, 'mmm'], [720, 7, 'mm']]) {
    build(path.join(out, `fw-edge-${lft}.docx`), ['', '  '].flatMap((tail) => Array.from({ length: 8 }, (_, k) => kase({ lft }, `${words(n)} ${stem}${'i'.repeat(k)}${tail}`))).join(''));
  }
}
