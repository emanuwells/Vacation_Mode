#!/usr/bin/env node
// Adaptação do migrador wells-layout: plano por defeito, backups locais e conflitos explícitos.
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import { createHash } from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import { activateEntrypoints } from './lib/collab.mjs';
import { distributionFiles } from './lib/distribution.mjs';

const source = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..');
const legacyNames = ['.agents', '.wells'];
const exists = file => fs.lstatSync(file, { throwIfNoEntry: false }) !== undefined;
const digest = data => createHash('sha256').update(data).digest('hex');
const hash = file => digest(fs.readFileSync(file));
const preserve = /^(state|knowledge|extensions|migration)\/|^adapters\/claude\/settings\.executor\.json$/;

function files(root, directory = root) {
  return fs.readdirSync(directory, { withFileTypes: true }).flatMap(entry => {
    const absolute = path.join(directory, entry.name);
    if (entry.isDirectory()) return files(root, absolute);
    if (!entry.isFile()) throw new Error(`Entrada não regular recusada: ${absolute}`);
    return [path.relative(root, absolute).split(path.sep).join('/')];
  });
}
// Ficheiros que distribuímos. O contrato deste projeto tem regras próprias; os outros recebem o genérico.
function distribution() {
  const canonical = new Map(distributionFiles(source).map(name => [name, path.join(source, name)]));
  const generic = path.join(source, 'templates', 'AGENTS.project.md');
  if (exists(generic)) canonical.set('AGENTS.md', generic);
  return canonical;
}
function copy(from, to) {
  fs.mkdirSync(path.dirname(to), { recursive: true });
  fs.copyFileSync(from, to, fs.constants.COPYFILE_EXCL);
  fs.chmodSync(to, fs.statSync(from).mode);
}
function addDefaults(destination) {
  const defaults = path.join(source, 'templates', 'runtime-defaults');
  for (const name of files(defaults)) {
    const to = path.join(destination, name);
    if (!exists(to)) copy(path.join(defaults, name), to);
  }
}
function writeLock(destination, canonical) {
  const lock = { version: JSON.parse(fs.readFileSync(path.join(source, 'manifest.json'), 'utf8')).version, files: {} };
  for (const [name, from] of canonical) lock.files[`.chuck/${name}`] = hash(from);
  fs.writeFileSync(path.join(destination, 'toolkit-lock.json'), JSON.stringify(lock, null, 2) + '\n');
}
function preservePermissions(p, next) {
  const dirs = new Map();
  const items = [];
  for (const [name, from] of p.local) {
    items.push({source: from, target: path.join(next, name)});
    let relative = path.posix.dirname(name);
    while (relative !== '.') {
      const oldDir = path.join(p.root, relative);
      const existingDir = path.join(p.target, relative);
      const fromDir = exists(existingDir) ? existingDir : oldDir;
      if (exists(fromDir) && fs.lstatSync(fromDir).isDirectory()) dirs.set(relative, fromDir);
      relative = path.posix.dirname(relative);
    }
  }
  items.push(...(p.permissionItems || []));
  const rootSource = exists(p.target) ? p.target : p.root;
  const directories = [{source: rootSource, target: next}, ...[...dirs.entries()]
    .sort(([a], [b]) => a.length - b.length).map(([name, from]) => ({source: from, target: path.join(next, name)}))];
  if (process.platform === 'win32') {
    const helper = path.join(source, 'tools', 'windows', 'copy-acl.ps1');
    const options = {input: JSON.stringify([...directories, ...items]), encoding: 'utf8'};
    let result = spawnSync('pwsh.exe', ['-NoProfile', '-NonInteractive', '-File', helper], options);
    if (result.error?.code === 'ENOENT') result = spawnSync('powershell.exe', ['-NoProfile', '-NonInteractive', '-File', helper], options);
    if (result.error || result.status !== 0) throw new Error(`Não foi possível preservar e verificar as ACLs: ${result.error?.message || result.stderr}`);
  } else if (process.platform === 'linux') {
    for (const item of [...directories, ...items]) {
      const read = spawnSync('getfacl', ['--absolute-names', '--', item.source], {encoding: 'utf8'});
      if (read.error || read.status !== 0) throw new Error(`Não foi possível ler ACL de ${item.source}: ${read.error?.message || read.stderr}`);
      const write = spawnSync('setfacl', ['--set-file=-', '--', item.target], {input: read.stdout, encoding: 'utf8'});
      if (write.error || write.status !== 0) throw new Error(`Não foi possível preservar ACL de ${item.target}: ${write.error?.message || write.stderr}`);
      const check = spawnSync('getfacl', ['--absolute-names', '--', item.target], {encoding: 'utf8'});
      const rules = text => text.split('\n').filter(line => line && !line.startsWith('#')).join('\n');
      if (check.error || check.status !== 0 || rules(check.stdout) !== rules(read.stdout)) throw new Error(`ACL divergente em ${item.target}`);
    }
  } else throw new Error(`Preservação de ACL não implementada para ${process.platform}.`);
}
function pack(destination, apply) {
  if (exists(destination)) throw new Error('Escolhe uma pasta nova para a distribuição.');
  console.log(`${apply ? 'Criar' : 'Simulação'}: distribuição offline em ${destination}`);
  if (!apply) return;
  const staging = fs.mkdtempSync(path.join(path.dirname(destination), '.chuck-pack-'));
  const runtime = path.join(staging, '.chuck');
  fs.mkdirSync(runtime);
  const canonical = distribution();
  for (const [name, from] of canonical) copy(from, path.join(runtime, name));
  addDefaults(runtime);
  writeLock(runtime, canonical);
  activateEntrypoints(staging, '.chuck', true);
  fs.renameSync(staging, destination);
}
function matches(file, expected) {
  if (!expected) return false;
  const data = fs.readFileSync(file);
  const normalized = Buffer.from(data.toString('utf8').replace(/\r\n/g, '\n'));
  return hash(file) === expected || (Buffer.from(data.toString('utf8')).equals(data) && digest(normalized) === expected);
}
function referenceChanges(project) {
  const candidates = ['README.md', 'COMMANDS.md', 'PROJECT_CONTEXT.md', '.gitignore', '.gitattributes'];
  for (const dir of ['docs', '.github', '.vscode']) {
    const root = path.join(project, dir);
    if (!exists(root)) continue;
    if (!fs.lstatSync(root).isDirectory() || fs.lstatSync(root).isSymbolicLink()) throw new Error(`Diretório de configuração não regular: ${dir}`);
    for (const name of files(root)) {
      if (/\.(?:md|txt|json|ya?ml|toml|sh|ps1|mjs|js)$/i.test(name) &&
          !/(^|\/)(?:secrets?|node_modules|\.env|history|historico|archive|archives|releases|adr)(?:\/|\.|$)/i.test(name)) candidates.push(`${dir}/${name}`);
    }
  }
  const changes = [];
  for (const relative of candidates) {
    const file = path.join(project, relative);
    if (!exists(file)) continue;
    if (!fs.lstatSync(file).isFile() || fs.lstatSync(file).isSymbolicLink()) throw new Error(`Configuração não regular: ${relative}`);
    const data = fs.readFileSync(file);
    if (data.length > 2 * 1024 * 1024 || data.includes(0)) continue;
    const text = data.toString('utf8');
    if (!Buffer.from(text).equals(data)) continue;
    const updated = text.split(/(?<=\n)/).map(line => {
      if (!/\.(?:agents|wells)[/\\]/.test(line) && !/(^|[\s`])\/wells\b/.test(line)) return line;
      return line.replace(/\.(?:agents|wells)([/\\])/g, '.chuck$1')
        .replace(/wells-toolkit\.mjs/g, 'chuck-toolkit.mjs').replace(/wells-finalize\.mjs/g, 'chuck-finalize.mjs')
        .replace(/(^|[\s`])\/wells\b/g, '$1/chuck').replace(/\bWELLS\b/g, 'Chuck');
    }).join('');
    if (updated !== text) changes.push({relative, source: file, originalHash: digest(data), data: updated});
  }
  return changes;
}
function plan(project) {
  const target = path.join(project, '.chuck');
  const old = legacyNames.filter(name => exists(path.join(project, name)));
  if (old.length > 1) throw new Error('Duas origens legadas encontradas: reconcilia-as antes de migrar.');
  if (!old.length) {
    if (exists(target)) {
      const remaining = referenceChanges(project);
      if (remaining.length) throw new Error(`Migração incompleta: referências legadas em ${remaining.map(item => item.relative).join(', ')}. Revê o backup antes de prosseguir.`);
      return { done: true };
    }
    throw new Error('Nenhum runtime legado encontrado.');
  }
  const root = path.join(project, old[0]);
  const info = fs.lstatSync(root);
  if (!info.isDirectory() || info.isSymbolicLink()) throw new Error('Origem legada não é uma pasta regular.');
  if (exists(target) && (!fs.lstatSync(target).isDirectory() || fs.lstatSync(target).isSymbolicLink())) throw new Error('Destino inválido.');
  const lockPath = path.join(root, 'toolkit-lock.json');
  const lock = exists(lockPath) ? JSON.parse(fs.readFileSync(lockPath, 'utf8')).files : {};
  if (!lock || typeof lock !== 'object') throw new Error('Lock legado inválido.');
  const canonical = distribution();
  const local = new Map();
  const conflicts = [];
  for (const name of files(root)) {
    if (name === 'toolkit-lock.json') continue;
    const from = path.join(root, name);
    const managed = matches(from, lock[`${old[0]}/${name}`]);
    // Distribuídos sem alterações em extensions/ e o guia do knowledge levam a versão atual: a antiga aponta para a pasta legada.
    if (managed && (name === 'knowledge/README.md' || (name.startsWith('extensions/') && canonical.has(name)))) continue;
    if (preserve.test(name) || !managed) {
      if (canonical.has(name) && !preserve.test(name) && hash(from) !== hash(canonical.get(name))) conflicts.push(`${old[0]}/${name}: personalizado e gerido`);
      else local.set(name, from);
    }
  }
  const seeds = {
    'state/TODO.md': ['tasks/todo.md', '.ai/state/todo.md', '.ai/TASKS.md'],
    'state/LESSONS.md': ['tasks/lessons.md', '.ai/state/lessons.md', '.ai/LESSONS.md'],
    'state/HANDOFF.md': ['docs/ai/ops/HANDOFF.md', '.ai/toolkit/operations/HANDOFF.md'],
    'state/DECISIONS.md': ['docs/ai/ops/DECISIONS.md', '.ai/toolkit/operations/DECISIONS.md'],
    'state/EVIDENCE.md': ['docs/ai/ops/EVIDENCE.md', '.ai/toolkit/operations/EVIDENCE.md']
  };
  for (const [name, candidates] of Object.entries(seeds)) {
    for (const candidate of candidates) {
      const from = path.join(project, candidate);
      if (!exists(from)) continue;
      if (!fs.lstatSync(from).isFile() || fs.lstatSync(from).isSymbolicLink()) throw new Error(`Estado legado não regular: ${candidate}`);
      const rel = path.relative(fs.realpathSync(project), fs.realpathSync(from));
      if (rel === '..' || rel.startsWith(`..${path.sep}`) || path.isAbsolute(rel)) throw new Error(`Estado legado fora do projeto: ${candidate}`);
      if (local.has(name) && hash(local.get(name)) !== hash(from)) conflicts.push(`${candidate}: diverge de ${name}`);
      else local.set(name, from);
    }
  }
  if (exists(target)) for (const name of files(target)) {
    const from = path.join(target, name);
    if (local.has(name) && hash(from) !== hash(local.get(name))) conflicts.push(`.chuck/${name}: diverge da origem`);
    else if (canonical.has(name) && !preserve.test(name) && hash(from) !== hash(canonical.get(name))) conflicts.push(`.chuck/${name}: diverge do runtime`);
    else local.set(name, from);
  }
  if (conflicts.length) throw new Error(`Conflitos; nenhuma alteração aplicada:\n${conflicts.join('\n')}`);
  return { root, target, old: old[0], canonical, local, rewrites: referenceChanges(project) };
}
function migrate(project, apply) {
  const p = plan(project);
  if (p.done) { console.log('Já migrado: .chuck/ existente e sem origem legada.'); return; }
  console.log(`${apply ? 'Aplicar' : 'Simulação'}: ${p.old} -> .chuck/; ${p.canonical.size} ficheiros geridos, ${p.local.size} locais preservados.`);
  for (const item of p.rewrites) console.log(`ATUALIZAR REFERÊNCIAS: ${item.relative}`);
  if (!apply) return;
  const workspace = path.join(project, 'workspaces');
  if (exists(workspace) && (!fs.lstatSync(workspace).isDirectory() || fs.lstatSync(workspace).isSymbolicLink())) throw new Error('workspaces inválido.');
  fs.mkdirSync(workspace, { recursive: true, mode: 0o700 });
  const staging = fs.mkdtempSync(path.join(workspace, 'chuck-migracao-'));
  const next = path.join(staging, 'next');
  fs.mkdirSync(next);
  for (const [name, from] of p.canonical) if (!p.local.has(name)) copy(from, path.join(next, name));
  for (const [name, from] of p.local) copy(from, path.join(next, name));
  const integrationLock = path.join(next, 'integrations', 'LOCK.json');
  if (exists(integrationLock)) {
    const data = JSON.parse(fs.readFileSync(integrationLock, 'utf8'));
    if (!Array.isArray(data.integrations)) throw new Error('Lock de integrações legado inválido.');
    for (const item of data.integrations) if (item.id === 'wells-knowledge-graph') item.id = 'chuck-knowledge-graph';
    if (typeof data.generatedFrom === 'string') data.generatedFrom = data.generatedFrom.replace(/^\.(?:agents|wells)\//, '.chuck/');
    fs.writeFileSync(integrationLock, JSON.stringify(data, null, 2) + '\n');
  }
  addDefaults(next);
  writeLock(next, p.canonical);
  preservePermissions(p, next);
  const extra = [];
  for (const item of p.rewrites) {
    const prepared = path.join(staging, 'next-files', item.relative);
    fs.mkdirSync(path.dirname(prepared), {recursive:true});
    fs.writeFileSync(prepared, item.data, {flag:'wx', mode: fs.statSync(item.source).mode});
    fs.chmodSync(prepared, fs.statSync(item.source).mode);
    extra.push({source:item.source, target:prepared});
  }
  if (extra.length) preservePermissions({...p, local:new Map(), permissionItems:extra}, next);
  for (const item of p.rewrites) if (hash(item.source) !== item.originalHash) throw new Error(`Ficheiro mudou durante a preparação: ${item.relative}`);
  let savedTarget = false, savedOld = false;
  const changed = [];
  try {
    if (exists(p.target)) { fs.renameSync(p.target, path.join(staging, 'previous-chuck')); savedTarget = true; }
    fs.renameSync(p.root, path.join(staging, 'legacy')); savedOld = true;
    fs.renameSync(next, p.target);
    for (const item of p.rewrites) {
      const saved = path.join(staging, 'project-files', item.relative);
      fs.mkdirSync(path.dirname(saved), {recursive:true});
      fs.renameSync(item.source, saved);
      changed.push(item);
      fs.renameSync(path.join(staging, 'next-files', item.relative), item.source);
    }
  } catch (error) {
    for (const item of changed.reverse()) {
      if (exists(item.source)) {
        if (hash(item.source) !== digest(Buffer.from(item.data))) throw new Error(`Recuperação manual necessária em ${staging}: ${item.relative}`);
        fs.unlinkSync(item.source);
      }
      fs.renameSync(path.join(staging, 'project-files', item.relative), item.source);
    }
    if (exists(p.target) && savedOld) fs.renameSync(p.target, next);
    if (savedOld) fs.renameSync(path.join(staging, 'legacy'), p.root);
    if (savedTarget) fs.renameSync(path.join(staging, 'previous-chuck'), p.target);
    throw error;
  }
  console.log(`Backup preservado em ${staging}`);
}
try {
  const args = process.argv.slice(2);
  const command = ['migrate', 'pack'].includes(args[0]) ? args.shift() : 'migrate';
  const [project, mode, ...extra] = args;
  if (!project || extra.length || (mode !== undefined && mode !== '--apply')) throw new Error('Uso: node .chuck/tools/chuck-layout.mjs [migrate|pack] <caminho> [--apply]');
  ({migrate, pack})[command](path.resolve(project), mode === '--apply');
} catch (error) { console.error(error.message); process.exitCode = 1; }
