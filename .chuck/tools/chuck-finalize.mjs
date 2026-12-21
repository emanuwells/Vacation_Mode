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
  if (prepared.status !== 0) process.stderr.write('Chuck: preparação de distribuição pendente. ' + (prepared.error?.message || prepared.stderr || '') + '\n');
}
