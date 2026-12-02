// The published type declarations (src/*.d.ts) compile as a consumer's project checks them: strict, the library's own
// .d.ts files checked, under Node's ESM resolution and a bundler's. (Under nodenext, imports between them without a .js
// extension failed, and WopiEditorOptions' onError didn't fit MountOptions'.)
import test from 'node:test';
import assert from 'node:assert/strict';
import { execFileSync } from 'node:child_process';
import fs from 'node:fs';

const files = fs.readdirSync('src').filter((n) => n.endsWith('.d.ts')).map((n) => `src/${n}`);

for (const mode of [['--module', 'nodenext'], ['--module', 'esnext', '--moduleResolution', 'bundler']]) {
  test(`type declarations compile (${mode.join(' ')})`, () => {
    let out = '';
    try {
      execFileSync(process.execPath, ['node_modules/typescript/bin/tsc', '--noEmit', '--strict', '--skipLibCheck', 'false', '--target', 'es2022', '--lib', 'es2022,dom', ...mode, ...files], { encoding: 'utf8' });
    } catch (e) {
      out = `${e.stdout || ''}${e.stderr || ''}` || String(e);
    }
    assert.equal(out, '', out);
  });
}
