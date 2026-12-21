#!/usr/bin/env node
/** Universal deterministic finalizer. Keep this cheap enough to run after every edit task. */
import path from 'node:path';
import fs from 'node:fs';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';

const here = path.dirname(fileURLToPath(import.meta.url));
const tool = path.join(here, 'watermark-hygiene.mjs');
const passthrough = process.argv.slice(2);
const hasProject = passthrough.includes('--project');
const hasScope = passthrough.includes('--changed') || passthrough.includes('--all');
const hasApply = passthrough.includes('--apply');
const args = [tool, ...(hasProject ? [] : ['--project', process.cwd()]), ...(hasScope ? [] : ['--changed']), ...(hasApply ? [] : ['--apply']), '--json', '--quiet', ...passthrough];
const result = spawnSync(process.execPath, args, { encoding: 'utf8' });
if (result.stdout) process.stdout.write(result.stdout);
if (result.stderr) process.stderr.write(result.stderr);
process.exitCode = result.status ?? 1;

// Only the canonical Chuck repository prepares distributions, never a consumer.
const project = path.resolve(hasProject ? passthrough[passthrough.indexOf('--project') + 1] : process.cwd());
const runtime = path.join(project, '.chuck');
if (result.status === 0 && fs.existsSync(path.join(project, 'docs/TOOLKIT.md')) &&
    fs.existsSync(path.join(project, 'bin/chuck')) && fs.existsSync(path.join(runtime, 'templates/AGENTS.project.md'))) {
  const prepared = spawnSync(process.execPath, [path.join(runtime, 'tools/chuck-toolkit.mjs'), 'refresh-template', '--prepare', '--changed'], { cwd: project, encoding: 'utf8' });
  if (prepared.stdout) process.stderr.write(prepared.stdout);
  // A distribuição tem estado próprio e não altera o resultado da implementação.
  let status = null;
  try { status = JSON.parse(fs.readFileSync(path.join(project, '.local/distributions/status.json'), 'utf8')); }
  catch { /* Sem registo: pendente. */ }
  const state = prepared.status !== 0 ? 'failed' : status?.state || 'pending';
  const label = { prepared: 'preparada', published: 'publicada', pending: 'pendente', failed: 'falhada' }[state] || state;
  process.stderr.write(`Chuck: implementação concluída; distribuição ${label}.\n`);
  if (state === 'failed') process.stderr.write((prepared.error?.message || prepared.stderr || '') + 'Retoma: node .chuck/tools/chuck-toolkit.mjs refresh-template --prepare\n');
}
