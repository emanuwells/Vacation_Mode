import test from 'node:test';
import assert from 'node:assert/strict';
import path from 'node:path';
import { parseFindings } from '../tools/lib/simplify.mjs';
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
