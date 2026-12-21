import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import fs from 'node:fs';
import os from 'node:os';
import { parseFindings, scanUI } from '../tools/lib/simplify.mjs';
const root = path.resolve('.');
test('compact findings preserve file, location, category and evidence', () => {
  const ruff = parseFindings('ruff', JSON.stringify([{ filename: path.join(root, 'a.py'), location: {row: 2}, code: 'F401', message: 'unused import' }]), root);
  assert.equal(ruff[0].file, 'a.py');
  assert.equal(ruff[0].line, 2);
  assert.equal(ruff[0].category, 'F401');
  const vulture = parseFindings('vulture', 'a.py:4: unused function (90% confidence)\n', root);
  assert.equal(vulture[0].line, 4);
  const knip = parseFindings('knip', JSON.stringify({files: ['unused.ts'], issues: [{file: 'main.ts', exports: [{name:'unused', line: 5}]}]}), root);
  assert.equal(knip.length, 2);
  assert.equal(knip[1].evidence, 'unused');
  assert.match(knip[1].recommendation, /dinâmicas/);
});


test('UI reports zoom restrictions and focus candidates without changing files', t => {
  const project = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-ui-'));
  t.after(() => fs.rmSync(project, { recursive: true, force: true }));
  const file = path.join(project, 'index.html');
  const source = `<meta name="viewport" content="width=device-width, user-scalable=no">\n<style>button:focus { outline: none; }</style>`;
  fs.writeFileSync(file, source);
  assert.deepEqual(scanUI(project, project).map(f => f.category), ['viewport-zoom', 'focus-candidate']);
  assert.equal(fs.readFileSync(file, 'utf8'), source);
});
