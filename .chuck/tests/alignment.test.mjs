import test from 'node:test';
import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { upstreamState, canonicalComparison } from '../tools/lib/alignment.mjs';

const root = process.cwd();
const temp = () => fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-align-'));
function git(cwd, ...args) {
  const result = spawnSync('git', ['-c', 'user.email=t@example.invalid', '-c', 'user.name=t', '-c', 'core.autocrlf=false', ...args], { cwd, encoding: 'utf8' });
  assert.equal(result.status, 0, result.stderr);
  return result.stdout.trim();
}
function write(directory, relative, content) {
  const target = path.join(directory, relative);
  fs.mkdirSync(path.dirname(target), { recursive: true });
  fs.writeFileSync(target, content);
}
function commit(directory, relative, content) {
  write(directory, relative, content);
  git(directory, 'add', '-A');
  git(directory, 'commit', '-qm', relative);
}
/** Remoto bare com dois clones: o observado e o que publica. */
function pair(name = 'repo') {
  const base = temp();
  const remote = path.join(base, `${name}.git`);
  git(base, 'init', '-q', '--bare', '-b', 'main', remote);
  const publisher = path.join(base, 'publisher');
  git(base, 'clone', '-q', remote, publisher);
  git(publisher, 'checkout', '-qB', 'main');
  commit(publisher, 'README.md', 'base\n');
  git(publisher, 'push', '-qu', 'origin', 'main');
  const local = path.join(base, 'local');
  git(base, 'clone', '-q', remote, local);
  return { remote, publisher, local };
}

test('upstream distingue referência confirmada, stale, atualizada e indisponível sem tocar na árvore', () => {
  const { remote, publisher, local } = pair();
  assert.equal(upstreamState(local).state, 'confirmed');
  assert.equal(upstreamState(local, { offline: true }).basis, 'local-ref');
  commit(publisher, 'novo.txt', 'novo\n');
  git(publisher, 'push', '-q');
  const head = git(local, 'rev-parse', 'HEAD');
  const stale = upstreamState(local);
  assert.equal(stale.state, 'stale');
  assert.equal(stale.basis, 'local-ref');
  assert.equal(git(local, 'rev-parse', 'origin/main'), head);
  const fetched = upstreamState(local, { fetch: true });
  assert.deepEqual([fetched.state, fetched.behind, fetched.basis, fetched.fetched], ['confirmed', 1, 'remote', true]);
  assert.equal(git(local, 'rev-parse', 'HEAD'), head);
  assert.equal(fs.existsSync(path.join(local, 'novo.txt')), false);
  fs.renameSync(remote, remote + '.off');
  assert.equal(upstreamState(local).state, 'unavailable');
});

test('runtime instalado é comparado com a distribuição canónica publicada', () => {
  const { publisher, local } = pair();
  const body = 'canon\n';
  const expected = crypto.createHash('sha256').update(body).digest('hex');
  const files = { '.chuck/tools/a.mjs': expected, '.chuck/extensions/registry.json': expected };
  commit(publisher, '.chuck/toolkit-lock.json', JSON.stringify({ version: '9.9.9', files }));
  git(publisher, 'push', '-q');
  git(local, 'pull', '-q');
  const project = temp();
  write(project, '.chuck/manifest.json', '{"version":"9.9.9"}');
  write(project, '.chuck/tools/a.mjs', 'canon\r\n');
  write(project, '.chuck/extensions/registry.json', 'personalizado\n');
  const aligned = canonicalComparison(project, { canonical: local });
  assert.deepEqual([aligned.status, aligned.refState, aligned.customised], ['aligned', 'confirmed', ['.chuck/extensions/registry.json']]);
  assert.equal(aligned.commit, git(local, 'rev-parse', 'HEAD'));
  write(project, '.chuck/tools/a.mjs', 'alterado\n');
  assert.equal(canonicalComparison(project, { canonical: local }).status, 'divergent');
  write(project, '.chuck/manifest.json', '{"version":"9.9.8"}');
  assert.equal(canonicalComparison(project, { canonical: local }).status, 'version-mismatch');
  assert.equal(canonicalComparison(project, { canonical: temp() }).status, 'unavailable');
  // Sem --canonical, só conta uma branch que segue o remoto oficial.
  const consumer = temp();
  const isolated = path.join(consumer, '.local/distributions/checkouts/Chuck_AI_Toolkit');
  git(consumer, 'clone', '-q', local, isolated);
  git(isolated, 'remote', 'add', 'oficial', 'https://example.invalid/Chuck_AI_Toolkit.git');
  git(isolated, 'remote', 'set-url', 'origin', local);
  assert.notEqual(canonicalComparison(consumer, { offline: true }).source, isolated);
});

test('distribuição falhada não bloqueia a implementação, retoma e confirma a publicação', () => {
  const project = temp();
  fs.cpSync(path.join(root, '.chuck'), path.join(project, '.chuck'), { recursive: true });
  for (const file of ['README.md', 'PROJECT_CONTEXT.md', 'COMMANDS.md', 'CHANGELOG.md', 'CONTRIBUTING.md', 'SECURITY.md', 'VERSION']) {
    fs.copyFileSync(path.join(root, file), path.join(project, file));
  }
  write(project, 'docs/TOOLKIT.md', '# Toolkit\n');
  write(project, 'bin/chuck', '#!/bin/sh\n');
  write(project, 'scripts/check_publish.py', 'raise SystemExit(1)\n');
  fs.rmSync(path.join(project, '.chuck/toolkit-lock.json'), { force: true });
  git(project, 'init', '-q');
  const env = { ...process.env, CHUCK_REPOS_PATH: temp() };
  const node = (...args) => spawnSync(process.execPath, args, { cwd: project, encoding: 'utf8', env });
  const tool = path.join(project, '.chuck/tools/chuck-toolkit.mjs');
  const finalize = () => node(path.join(project, '.chuck/tools/chuck-finalize.mjs'));
  const status = () => JSON.parse(fs.readFileSync(path.join(project, '.local/distributions/status.json'), 'utf8'));

  const failed = finalize();
  assert.equal(failed.status, 0, failed.stderr);
  assert.match(failed.stderr, /implementação concluída; distribuição falhada/);
  assert.equal(status().state, 'failed');

  fs.rmSync(path.join(project, 'scripts'), { recursive: true });
  const prepared = finalize();
  assert.match(prepared.stderr, /distribuição preparada/);
  const distributions = path.join(project, '.local/distributions');
  const bundle = path.join(distributions, fs.readdirSync(distributions).find(name => name.startsWith('Chuck_AI_Toolkit-')));
  fs.rmSync(path.join(bundle, '.chuck/INDEX.md'));
  const resumed = node(tool, 'refresh-template', '--prepare');
  assert.equal(resumed.status, 0, resumed.stderr);
  assert.ok(fs.existsSync(path.join(bundle, '.chuck/INDEX.md')));

  const checkouts = path.join(distributions, 'checkouts');
  fs.mkdirSync(checkouts, { recursive: true });
  write(bundle, '.chuck/toolkit-lock.json', 'null');
  assert.equal(node(tool, 'refresh-template', '--prepare').status, 0);
  // Um pacote removido é reconstruído pelo finalizador seguinte.
  fs.rmSync(bundle, { recursive: true });
  assert.match(finalize().stderr, /distribuição preparada/);
  assert.ok(fs.existsSync(path.join(bundle, '.chuck/toolkit-lock.json')));

  const lock = fs.readFileSync(path.join(bundle, '.chuck/toolkit-lock.json'), 'utf8');
  for (const name of ['Chuck_AI_Toolkit', 'Chuck_Project_Template']) {
    const destination = pair(name);
    // O Project Template recebe só o lock: não conta como publicado.
    if (name === 'Chuck_AI_Toolkit') fs.cpSync(path.join(bundle, '.chuck'), path.join(destination.publisher, '.chuck'), { recursive: true });
    commit(destination.publisher, '.chuck/toolkit-lock.json', lock);
    git(destination.publisher, 'push', '-q');
    git(checkouts, 'clone', '-q', destination.remote, name);
  }
  const partial = JSON.parse(node(tool, 'refresh-template', '--status').stdout);
  assert.equal(partial.state, 'prepared');
  assert.deepEqual(partial.destinations.map(item => item.state), ['published', 'outdated']);

  const template = path.join(checkouts, 'Chuck_Project_Template');
  fs.cpSync(path.join(bundle, '.chuck'), path.join(template, '.chuck'), { recursive: true });
  git(template, 'add', '-A');
  git(template, 'commit', '-qm', 'runtime');
  git(template, 'push', '-q');
  // Uma pasta residual não impede o estado global.
  fs.mkdirSync(path.join(checkouts, 'residual'));
  assert.equal(JSON.parse(node(tool, 'refresh-template', '--status').stdout).state, 'published');
  // Um pacote na raiz do Toolkit com outra versão não conta como publicado.
  const toolkit = path.join(checkouts, 'Chuck_AI_Toolkit');
  write(toolkit, 'package.json', '{"name":"chuck-ai-toolkit","version":"0.0.1"}\n');
  git(toolkit, 'add', 'package.json');
  git(toolkit, 'commit', '-qm', 'pacote antigo');
  git(toolkit, 'push', '-q');
  const drifted = JSON.parse(node(tool, 'refresh-template', '--status').stdout);
  assert.deepEqual([drifted.state, drifted.destinations[0].state, drifted.destinations[0].reason], ['prepared', 'outdated', 'package.json com outra versão']);
  write(toolkit, 'package.json', 'não é JSON');
  git(toolkit, 'commit', '-qam', 'pacote inválido');
  git(toolkit, 'push', '-q');
  assert.equal(JSON.parse(node(tool, 'refresh-template', '--status').stdout).destinations[0].reason, 'package.json inválido');
  // Acima do limite de leitura o ficheiro existe mas não se consegue ler.
  write(toolkit, 'package.json', 'x'.repeat(17 * 1024 * 1024));
  git(toolkit, 'commit', '-qam', 'pacote ilegível');
  git(toolkit, 'push', '-q');
  assert.equal(JSON.parse(node(tool, 'refresh-template', '--status').stdout).destinations[0].state, 'unverified');
  git(toolkit, 'rm', '-q', 'package.json');
  git(toolkit, 'commit', '-qm', 'sem pacote');
  git(toolkit, 'push', '-q');
  assert.equal(JSON.parse(node(tool, 'refresh-template', '--status').stdout).state, 'published');
  git(template, 'remote', 'set-url', 'origin', pair('fork').remote);
  assert.equal(JSON.parse(node(tool, 'refresh-template', '--status').stdout).state, 'prepared');
});
