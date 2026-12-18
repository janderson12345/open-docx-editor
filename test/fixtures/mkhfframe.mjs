// Builds test/fixtures/hf-page-frame.docx: page numbers in frames (w:framePr) in a header and a footer, as Word lays them
// out (its PDF of this file, features.mjs): the footer's the "Page Numbers (Bottom of Page)" frame (wrap none, at the
// margin's right, anchored to the text 1 twip down) before a paragraph of text, the header's the same wrapped around,
// over 70 paragraphs with a bottom margin of 0.625in and the footer 0.5in from the foot. Word draws each number at the
// right margin on the line of the paragraph after it, and neither adds to its story's height: 49 lines on page 1. (The
// frames had been ordinary first lines at the left, the footer a line taller: 48 lines.)
import '../setup.js';
import fs from 'fs';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { blankDocxBytes } from '../../src/index.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const NSS = `xmlns:w="${W}" xmlns:r="${R}"`;
const run = (t) => `<w:r><w:t xml:space="preserve">${t}</w:t></w:r>`;
const page = ['<w:fldChar w:fldCharType="begin"/>', '<w:instrText xml:space="preserve"> PAGE </w:instrText>', '<w:fldChar w:fldCharType="separate"/>', '<w:t>1</w:t>', '<w:fldChar w:fldCharType="end"/>'].map((x) => `<w:r>${x}</w:r>`).join('');
const frame = (wrap) => `<w:framePr w:wrap="${wrap}" w:hAnchor="margin" w:vAnchor="text" w:xAlign="right" w:y="1"/>`;
const para = (content, ppr = '') => `<w:p><w:pPr>${ppr}</w:pPr>${content}</w:p>`;
const story = (tag, xml) => strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:${tag} ${NSS}>${xml}</w:${tag}>`);

const files = unzipSync(blankDocxBytes());
files['word/header1.xml'] = story('hdr', para(page, frame('around')) + para(run('Header text')));
files['word/footer1.xml'] = story('ftr', para(page, frame('none')) + para(run('Footer text after the frame'), '<w:ind w:right="360"/>'));
const rels = 'word/_rels/document.xml.rels';
files[rels] = strToU8(strFromU8(files[rels]).replace('</Relationships>', `<Relationship Id="rIdHdr" Type="${R}/header" Target="header1.xml"/><Relationship Id="rIdFtr" Type="${R}/footer" Target="footer1.xml"/></Relationships>`));
const ct = '[Content_Types].xml';
files[ct] = strToU8(strFromU8(files[ct]).replace('</Types>', '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>'
  + '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>'));
const main = 'word/document.xml';
let doc = strFromU8(files[main]);
const body = Array.from({ length: 70 }, (_, i) => para(run(`Paragraph ${i + 1}: the quick brown fox jumps over the lazy dog.`), '<w:spacing w:after="0" w:line="240" w:lineRule="auto"/>')).join('');
doc = doc.replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`);
doc = doc.replace(/<w:sectPr\b([^>]*)>/, '<w:sectPr$1><w:headerReference w:type="default" r:id="rIdHdr"/><w:footerReference w:type="default" r:id="rIdFtr"/>');
doc = doc.replace(/<w:pgMar\b[^>]*\/>/, '<w:pgMar w:top="1440" w:right="1440" w:bottom="900" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>');
doc = doc.replace(/<w:document\b[^>]*>/, `<w:document ${NSS}>`);
files[main] = strToU8(doc);
fs.writeFileSync(new URL('./hf-page-frame.docx', import.meta.url), zipSync(files));
