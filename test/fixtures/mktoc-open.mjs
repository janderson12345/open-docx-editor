// Builds test/fixtures/toc-open.docx: a generated document's table of contents as Word fills it in on opening. The TOC
// field (in a "Contents" content control) is empty, begin, instruction, separate and then end in the next paragraph
// with nothing between, its begin marked dirty, and settings.xml asks for the fields to be updated on opening
// (w:updateFields). Headings 1 and 2 follow, each on a page of its own.
import '../setup.js';
import fs from 'fs';
import { unzipSync, zipSync, strFromU8, strToU8 } from 'fflate';
import { blankDocxBytes } from '../../src/index.js';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const heading = (lvl, text) => `<w:p><w:pPr><w:pStyle w:val="Heading${lvl}"/><w:pageBreakBefore/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const para = (text) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const toc = '<w:sdt><w:sdtPr><w:alias w:val="Contents"/></w:sdtPr><w:sdtContent>'
  + '<w:p><w:r><w:fldChar w:fldCharType="begin" w:dirty="true"/><w:instrText xml:space="preserve">TOC \\h \\o "1-2"</w:instrText><w:fldChar w:fldCharType="separate"/></w:r></w:p>'
  + '<w:p><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:sdtContent></w:sdt>';
const body = para('Funding report') + toc
  + heading(1, 'Introduction') + para('Why the report exists.')
  + heading(2, 'Scope') + para('What it covers.')
  + heading(1, 'Contract years') + para('One section a year.')
  + heading(3, 'Too deep for the table') + para('A level 3 heading, outside "1-2".');

const files = unzipSync(blankDocxBytes());
const main = 'word/document.xml';
files[main] = strToU8(strFromU8(files[main]).replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`));
files['word/settings.xml'] = strToU8(`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<w:settings xmlns:w="${W}"><w:updateFields/></w:settings>`);
const rels = 'word/_rels/document.xml.rels';
files[rels] = strToU8(strFromU8(files[rels]).replace('</Relationships>', '<Relationship Id="rIdSettings" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/></Relationships>'));
const ct = '[Content_Types].xml';
files[ct] = strToU8(strFromU8(files[ct]).replace('</Types>', '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/></Types>'));
fs.writeFileSync(new URL('./toc-open.docx', import.meta.url), zipSync(files));
