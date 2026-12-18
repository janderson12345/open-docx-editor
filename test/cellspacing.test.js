import './setup.js';
import { test } from 'node:test';
import assert from 'node:assert/strict';
import { DOMParser } from '@xmldom/xmldom';
import { zipSync, unzipSync, strToU8, strFromU8 } from 'fflate';
import { DocxSession } from '../src/ooxml/docx.js';
import { blankDocxBytes } from '../src/index.js';
import { readStyles, tableCellCss, cellSpacingTw, tableSpacing, spacedBoxes } from '../src/ooxml/styles.js';
import { EditorState } from 'prosemirror-state';
import { joinsPlugin } from '../src/editor/joins.js';

// Cells set apart (w:tblCellSpacing): Word leaves twice the spacing between the cells, between the rows and inside the
// table's outer lines, each cell drawing a box of its own (Word's prints of generated tables at 10, 20 and 40 twips).

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const parseXml = (s) => new DOMParser().parseFromString(s, 'text/xml');
const pkg = { partByType: () => 'styles.xml', xml: () => parseXml(`<w:styles ${W}></w:styles>`) };

test('cell spacing reads from the table, a row\'s exceptions or the row itself, nil as none', () => {
  assert.equal(cellSpacingTw('<w:tblPr><w:tblCellSpacing w:w="20" w:type="dxa"/></w:tblPr>'), 20);
  assert.equal(cellSpacingTw('<w:trPr><w:tblCellSpacing w:w="0" w:type="nil"/></w:trPr>'), 0);
  assert.equal(cellSpacingTw('<w:tblPr/>'), null);
  assert.equal(cellSpacingTw('<w:tblCellSpacing w:w="5000" w:type="dxa"/>'), 1584);
  const row = (trPr, tblPrEx) => ({ attrs: { trPr, tblPrEx } });
  const table = (tblPr, rows) => ({ attrs: { tblPr }, forEach: (f) => rows.forEach(f) });
  const own = '<w:tblPr><w:tblCellSpacing w:w="20" w:type="dxa"/></w:tblPr>';
  assert.deepEqual(tableSpacing(table(own, [row(), row('<w:trPr><w:tblCellSpacing w:w="40" w:type="dxa"/></w:trPr>'), row('<w:trPr><w:tblCellSpacing w:w="0" w:type="nil"/></w:trPr>')])), [20, 40, 0]);
  assert.equal(tableSpacing(table('<w:tblPr/>', [row(), row()])), null);
});

const cellsOf = (nRows, cols, tcW) => {
  const cells = [];
  for (let row = 0; row < nRows; row++) cols.forEach((w, col) => cells.push({ row, col, rowspan: 1, colspan: 1, tcPr: tcW ? [['tcW', `<w:tcW w:w="${tcW[col]}" w:type="dxa"/>`]] : [], node: { attrs: { colwidth: [w] } } }));
  return cells;
};

test('cells whose widths fit the grid with the gaps stand at those widths, a gap apart', () => {
  // Two 100px (1500tw) columns, 15tw spacing (a 2px gap): Word writes each cell 3px narrower, 1455tw.
  const cells = cellsOf(1, [100, 100], [1455, 1455]);
  const geo = spacedBoxes(cells, 2, [15]);
  assert.deepEqual([geo.box(cells[0]).start, geo.box(cells[0]).end], [2, 99]);
  assert.deepEqual([geo.box(cells[1]).start, geo.box(cells[1]).end], [101, 198]);
  assert.equal(geo.bounds[1], 100); // the column drawn up to the middle of the gap
});

const pads = (c) => ['left', 'right', 'top', 'bottom'].map((side) => Number(new RegExp(`(?:^|;)padding-${side}:([\\d.]+)px`).exec(c)?.[1] ?? NaN));

test('the first cell\'s text starts the gap and the outer line in; each cell draws its own lines, no shared border', () => {
  const tblPr = `<w:tblPr><w:tblCellSpacing w:w="15" w:type="dxa"/><w:tblBorders>${['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((s) => `<w:${s} w:val="single" w:sz="6" w:space="0" w:color="000000"/>`).join('')}</w:tblBorders></w:tblPr>`;
  const cells = cellsOf(2, [100, 100], [1455, 1455]);
  const { css } = tableCellCss(readStyles(pkg), tblPr, 2, 2, cells, parseXml, undefined, 15, undefined, [15, 15]);
  for (const c of css) assert.match(c, /border:none/);
  const [l0, r0] = pads(css[0]);
  const [l1, r1] = pads(css[1]);
  assert.equal(l0, 1 + 2 + 7); // the table's 0.75pt line, the 2px gap, the cell's own margin (its own line inside that room)
  assert.equal(r1, 1 + 2 + 7);
  assert.ok(r0 > 7 && l1 > 7, 'cells either side of the gap keep their own lines\' room');
  assert.match(css[0], /linear-gradient/); // the boxes drawn as backgrounds
});

function docWith(body) {
  const files = unzipSync(blankDocxBytes());
  files['word/document.xml'] = strToU8(strFromU8(files['word/document.xml']).replace(/<w:body>[\s\S]*?(<w:sectPr)/, `<w:body>${body}$1`));
  return zipSync(files);
}

test('a spaced table keeps its grid\'s width, its cells\' narrower widths given back the gaps, and saves its spacing', () => {
  const tc = (t) => `<w:tc><w:tcPr><w:tcW w:w="8078" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc>`;
  const tbl = '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/><w:tblCellSpacing w:w="15" w:type="dxa"/></w:tblPr>'
    + '<w:tblGrid><w:gridCol w:w="8138"/></w:tblGrid>'
    + `<w:tr><w:trPr><w:tblCellSpacing w:w="15" w:type="dxa"/></w:trPr>${tc('One')}</w:tr><w:tr>${tc('Two')}</w:tr></w:tbl><w:p/>`;
  const s = new DocxSession(docWith(tbl));
  let table;
  s.doc.forEach((n) => { if (n.type.name === 'table') table = n; });
  assert.equal(table.firstChild.firstChild.attrs.colwidth[0], 542.53); // 8138tw, not the cells' 8078
  assert.deepEqual(tableSpacing(table), [15, 15]);
  const xml = strFromU8(unzipSync(s.save())['word/document.xml']);
  assert.match(xml, /<w:tblPr>[\s\S]*?<w:tblCellSpacing w:w="15" w:type="dxa"\/>[\s\S]*?<\/w:tblPr>/);
  assert.match(xml, /<w:trPr>[\s\S]*?<w:tblCellSpacing w:w="15" w:type="dxa"\/>[\s\S]*?<\/w:trPr>/);
});

test('an empty paragraph with its mark hidden between two tables takes no room, as Word joins the tables', () => {
  const tbl = (t) => `<w:tbl><w:tblPr><w:tblCellSpacing w:w="15" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:p><w:r><w:t>${t}</w:t></w:r></w:p></w:tc></w:tr></w:tbl>`;
  const hidden = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr></w:p>';
  const shown = '<w:p><w:pPr><w:rPr><w:vanish/></w:rPr></w:pPr><w:r><w:t>Kept</w:t></w:r></w:p>';
  const s = new DocxSession(docWith(tbl('One') + hidden + tbl('Two') + shown + tbl('Three') + '<w:p/>'));
  const state = EditorState.create({ doc: s.doc, plugins: [joinsPlugin] });
  const set = joinsPlugin.getState(state);
  const away = (set.set || set).find().filter((d) => d.type.attrs?.class === 'odx-hjoined-away').map((d) => state.doc.nodeAt(d.from));
  assert.equal(away.length, 1); // the empty one only: a paragraph with text before a table stays
  assert.equal(away[0].content.size, 0);
});
