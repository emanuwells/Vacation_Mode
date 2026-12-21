/** Confirma referências remotas e compara o runtime instalado com a distribuição oficial. Nunca altera árvores de trabalho. */
import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { matchesHash, matchesContent } from './distribution.mjs';

const OFFICIAL = /(?:[/:\\])Chuck_AI_Toolkit(?:\.git)?\/?$/i;

export function git(project, args, timeout = 20000) {
  const env = { ...process.env, GIT_TERMINAL_PROMPT: '0', GCM_INTERACTIVE: 'never' };
  env.GIT_SSH_COMMAND ||= 'ssh -o BatchMode=yes -o ConnectTimeout=10';
  return spawnSync('git', args, { cwd: project, encoding: 'utf8', env, timeout, maxBuffer: 16 * 1024 * 1024 });
}
const output = result => (result.status === 0 ? result.stdout.trim() : null);

/** Raiz do checkout principal, também quando o projeto é um worktree. */
function mainCheckout(project) {
  const common = output(git(project, ['rev-parse', '--git-common-dir']));
  return common ? path.dirname(path.resolve(project, common)) : path.resolve(project);
}

/**
 * Estado do upstream. `confirmed`: a referência local coincide com o remoto; `stale`: o remoto avançou ou mudou;
 * `unavailable`: o remoto não respondeu; `not-checked`: pedido offline. `basis` diz de onde vêm ahead/behind.
 */
export function upstreamState(project, { offline = false, fetch = false } = {}) {
  const branch = output(git(project, ['symbolic-ref', '--short', '-q', 'HEAD']));
  const remote = branch && output(git(project, ['config', `branch.${branch}.remote`]));
  const merge = branch && output(git(project, ['config', `branch.${branch}.merge`]));
  if (!remote || !merge) return { state: 'no-upstream', remote: null, ref: null, localSha: null, remoteSha: null, ahead: null, behind: null, basis: 'unknown', fetched: false };
  const tracking = () => output(git(project, ['rev-parse', '--verify', '-q', '@{upstream}']));
  let localSha = tracking();
  let remoteSha = null;
  let state = 'not-checked';
  let fetched = false;
  if (!offline) {
    remoteSha = output(git(project, ['ls-remote', '--exit-code', remote, merge]))?.split(/\s+/)[0] || null;
    state = !remoteSha ? 'unavailable' : remoteSha === localSha ? 'confirmed' : 'stale';
    if (state === 'stale' && fetch) {
      fetched = git(project, ['fetch', '--quiet', '--no-tags', remote], 60000).status === 0;
      localSha = tracking();
      if (localSha === remoteSha) state = 'confirmed';
    }
  }
  // Com o objeto remoto presente, a divergência é calculada face ao remoto mesmo sem fetch.
  const known = remoteSha && git(project, ['cat-file', '-e', `${remoteSha}^{commit}`]).status === 0;
  const target = known ? remoteSha : localSha;
  const counts = target ? output(git(project, ['rev-list', '--left-right', '--count', `HEAD...${target}`])) : null;
  const [ahead, behind] = counts ? counts.split(/\s+/).map(Number) : [null, null];
  return {
    state, remote, ref: `${remote}/${merge.replace(/^refs\/heads\//, '')}`, localSha, remoteSha, ahead, behind,
    basis: !counts ? 'unknown' : known ? 'remote' : 'local-ref', fetched
  };
}

/** Lê os ficheiros de um commit num único processo; os ausentes ficam fora do resultado. */
export function commitFiles(directory, commit, paths) {
  const result = spawnSync('git', ['cat-file', '--batch'], {
    cwd: directory, input: paths.map(file => `${commit}:${file}\n`).join(''), maxBuffer: 256 * 1024 * 1024, timeout: 120000
  });
  const files = new Map();
  if (result.status !== 0) return files;
  let offset = 0;
  for (const file of paths) {
    const end = result.stdout.indexOf(10, offset);
    if (end < 0) break;
    const [, type, size] = result.stdout.subarray(offset, end).toString('utf8').split(' ');
    offset = end + 1;
    if (type !== 'blob') continue;
    files.set(file, result.stdout.subarray(offset, offset + Number(size)));
    offset += Number(size) + 1;
  }
  return files;
}

/** Ficheiros publicados num commit que faltam ou divergem do lock preparado. */
export function publishedDifferences(directory, commit, files) {
  const published = commitFiles(directory, commit, Object.keys(files));
  return compareFiles(files, (relative, expected) => published.has(relative) && matchesContent(published.get(relative), expected));
}

/** Diferenças entre ficheiros instalados e um lock. As extensões são personalizações preservadas. */
export function compareFiles(files, matches) {
  const differing = [];
  const customised = [];
  for (const [relative, expected] of Object.entries(files)) {
    if (matches(relative, expected)) continue;
    (relative.startsWith('.chuck/extensions/') ? customised : differing).push(relative);
  }
  return { differing, customised };
}

function readJson(text) {
  try { return JSON.parse(text); }
  catch { return null; }
}

/** Candidatos a distribuição oficial: explícito, variável de ambiente, checkout adjacente ou isolado. */
function canonicalCandidates(project, explicit) {
  const chosen = explicit || process.env.CHUCK_CANONICAL_PATH;
  if (chosen) return [{ directory: path.resolve(chosen), explicit: true }];
  const checkout = mainCheckout(project);
  const repositories = path.resolve(process.env.CHUCK_REPOS_PATH || path.dirname(checkout));
  const isolated = root => path.join(root, '.local', 'distributions', 'checkouts', 'Chuck_AI_Toolkit');
  const directories = [isolated(path.resolve(project)), isolated(checkout), path.join(repositories, 'Chuck_AI_Toolkit'), isolated(path.join(repositories, 'Chuck'))];
  return [...new Set(directories)].map(directory => ({ directory, explicit: false }));
}

export function canonicalComparison(project, { canonical, offline = false, fetch = false } = {}) {
  let chosen = null;
  for (const { directory, explicit } of canonicalCandidates(project, canonical)) {
    if (!fs.existsSync(path.join(directory, '.git'))) continue;
    const upstream = upstreamState(directory, { offline, fetch });
    // Conta o remoto efetivamente consultado pela branch, não apenas o `origin`.
    const remoteUrl = output(git(directory, ['config', '--get', `remote.${upstream.remote || 'origin'}.url`]));
    if (!explicit && (!upstream.remote || !OFFICIAL.test(remoteUrl || ''))) continue;
    // Lê a referência publicada, não a árvore de trabalho do checkout.
    const ref = upstream.localSha ? '@{upstream}' : 'HEAD';
    const commit = output(git(directory, ['rev-parse', ref]));
    const lock = commit && readJson(output(git(directory, ['show', `${commit}:.chuck/toolkit-lock.json`])) || '');
    if (!lock?.files) continue;
    const candidate = { lock, provenance: { source: directory, remote: remoteUrl, commit, refState: upstream.state, explicit } };
    chosen ||= candidate;
    if (upstream.state === 'confirmed') { chosen = candidate; break; }
  }
  if (!chosen) return { status: 'unavailable', reason: 'sem checkout local da distribuição oficial (--canonical CAMINHO)' };
  // No repositório de origem o contrato é próprio, não o genérico distribuído.
  const source = fs.existsSync(path.join(project, 'docs/TOOLKIT.md')) && fs.existsSync(path.join(project, 'bin/chuck'));
  const { differing, customised } = compareFiles(chosen.lock.files, (relative, expected) => {
    if (source && relative === '.chuck/AGENTS.md') return true;
    const file = path.join(project, relative);
    return fs.existsSync(file) && matchesHash(file, expected);
  });
  const installed = readJson(fs.existsSync(path.join(project, '.chuck/manifest.json')) ? fs.readFileSync(path.join(project, '.chuck/manifest.json'), 'utf8') : '')?.version || null;
  const status = installed !== chosen.lock.version ? 'version-mismatch' : differing.length ? 'divergent' : 'aligned';
  return {
    status, installed, canonical: chosen.lock.version, ...chosen.provenance,
    differingCount: differing.length, differing: differing.slice(0, 20), customised: customised.slice(0, 20)
  };
}
