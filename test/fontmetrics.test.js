import { test } from 'node:test';
import assert from 'node:assert/strict';
import { fontMetrics, eastMetrics } from '../src/fonts/wordmetrics.js';
import { lineFactor, fontCss, fontStack } from '../src/ooxml/props.js';
import { ASCENT, wordAscent } from '../src/editor/baseline.js';

test('Word\'s line and ascent come from the fonts\' own numbers, as measured in Word\'s prints', () => {
  // Calibri: hhea and Windows totals equal (1.2207); hhea's ascender + line gap 0.9707, Word's mixed-line ascent its
  // Windows ascent 0.9521 and its Windows descent 0.2686 (larger than hhea's 0.25).
  assert.deepEqual(fontMetrics('calibri'), { line: 1.2207, ascent: 0.9707, wordAscent: 0.9521, winDescent: 0.2686 });
  // Arial: hhea's total is the larger, the difference above the Windows ascent.
  assert.equal(fontMetrics('arial').line, 1.1499);
  assert.equal(fontMetrics('arial').wordAscent, 0.938);
  // Corbel: the Windows total is the larger (its hhea total is 1.2075).
  assert.equal(fontMetrics('corbel').line, 1.2207);
  // Aptos asks for its typo metrics (its Windows total is 1.2847).
  assert.equal(fontMetrics('aptos').line, 1.2207);
  // Stand-ins take their original's numbers; unknown names (and prototype names) have none.
  assert.deepEqual(fontMetrics('carlito'), fontMetrics('calibri'));
  assert.equal(fontMetrics('book antiqua x'), null);
  assert.equal(fontMetrics('constructor'), null);
  // MS Gothic: 220 and 36 of 256, each 1.3 times, cut to a whole unit.
  assert.deepEqual(eastMetrics('ms gothic'), [258 / 256, 332 / 256]);
  assert.equal(eastMetrics('arial'), null);
  // The tables that use them.
  assert.equal(lineFactor('Calibri'), 1.2207);
  assert.equal(ASCENT.calibri, 0.9707);
  assert.equal(wordAscent('calibri'), 0.9521);
  assert.equal(wordAscent('corbel'), undefined);
});

test('Segoe UI\'s other weights, and fonts the browser finds only by their full name, have Word\'s numbers', () => {
  // Every Segoe UI weight has Segoe UI's line and ascent (one set of vertical metrics in all its files); Semilight and
  // Black had been sized as Cambria, Word's fallback for a name the editor didn't know, and printed 0.7px low.
  for (const w of ['Light', 'Semilight', 'Semibold', 'Black']) {
    assert.equal(lineFactor(`Segoe UI ${w}`), lineFactor('Segoe UI'), w);
    assert.equal(ASCENT[`segoe ui ${w.toLowerCase()}`], ASCENT['segoe ui'], w);
  }
  // Arial Rounded MT Bold and Franklin Gothic Medium Cond: their own lines, not Cambria's.
  assert.equal(lineFactor('Arial Rounded MT Bold'), fontMetrics('arial rounded mt bold').line);
  assert.notEqual(lineFactor('Arial Rounded MT Bold'), lineFactor('Cambria'));
  assert.equal(lineFactor('Franklin Gothic Medium Cond'), fontMetrics('franklin gothic medium cond').line);
});

test('text in a symbol-charset font breaks between any two characters, as Word breaks it', () => {
  for (const f of ['Wingdings', 'Wingdings 2', 'Wingdings 3', 'Webdings', 'Symbol']) assert.match(fontCss(f), /line-break:anywhere;white-space:break-spaces/, f);
  for (const f of ['Segoe UI Symbol', 'Calibri', 'Symbolic Sans']) assert.doesNotMatch(fontCss(f), /line-break|white-space/, f);
});

test('Segoe UI Symbol: its line and baseline as Segoe UI, and Calibri then Arial draw the letters it lacks', () => {
  assert.equal(lineFactor('Segoe UI Symbol'), lineFactor('Segoe UI'));
  assert.equal(fontMetrics('segoe ui symbol').ascent, fontMetrics('segoe ui').ascent);
  const stack = fontStack('Segoe UI Symbol').split(', ');
  assert.equal(stack[0], '"Segoe UI Symbol"');
  assert.ok(stack.indexOf('"Calibri"') > 0 && stack.indexOf('"Calibri"') < stack.indexOf('"Arial"'), stack.join(', '));
  assert.equal(stack.at(-1), 'sans-serif');
});
