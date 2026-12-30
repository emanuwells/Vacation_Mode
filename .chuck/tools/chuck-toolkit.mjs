#!/usr/bin/env node
/**
 * Chuck runtime 2.7.0
 *
 * Gere a biblioteca universal `.chuck/`, instala adaptadores pessoais opcionais
 * e aplica/migra projetos com simulação, backup, auditoria e preservação de estado.
 */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { fileURLToPath } from 'node:url';
import { spawnSync } from 'node:child_process';
import { knowledgeCommand, auditKnowledge } from './lib/knowledge.mjs';
import { redactSecrets } from './lib/inputs.mjs';
import { integrationsCommand, auditIntegrations } from './lib/integrations.mjs';
import { githubCommand } from './lib/github.mjs';
import { reviewCommand } from './lib/review.mjs';
import { collabCommand, activateEntrypoints } from './lib/collab.mjs';
import { cloudCommand } from './lib/cloud.mjs';
import { checkpointCommand } from './lib/checkpoint.mjs';
import { efficiencyCommand } from './lib/efficiency.mjs';
import { simplifyCommand } from './lib/simplify.mjs';
import { contextCommand } from './lib/context.mjs';
import { reaCommand } from './lib/rea.mjs';
import { distributable, distributionFiles, matchesHash } from './lib/distribution.mjs';
import { git, upstreamState, publishedDifferences } from './lib/alignment.mjs';

const TOOL_FILE = fileURLToPath(import.meta.url);
const TOOLKIT_ROOT = path.resolve(path.dirname(TOOL_FILE), '..', '..');
const RUNTIME_MANIFEST = JSON.parse(fs.readFileSync(path.join(TOOLKIT_ROOT, '.chuck', 'manifest.json'), 'utf8'));
const VERSION = RUNTIME_MANIFEST.version;
const START = '<!-- CHUCK RUNTIME START -->';
const END = '<!-- CHUCK RUNTIME END -->';
const USER_HOME = path.resolve(process.env.CHUCK_HOME || os.homedir());

const STATE_FILES = new Set([
  '.chuck/state/TODO.md',
  '.chuck/state/HANDOFF.md',
  '.chuck/state/LESSONS.md',
  '.chuck/state/DECISIONS.md',
  '.chuck/state/EVIDENCE.md',
  '.chuck/knowledge/SOURCES.yml',
  '.chuck/knowledge/GRAPH.json',
  '.chuck/knowledge/INDEX.md',
  '.chuck/knowledge/LOG.md'
]);

const ROOT_AGENT_FILES = ['AGENTS.md', 'CLAUDE.md', 'GEMINI.md'];
const PROVIDER_ROOTS = ['.claude', '.codex', '.cursor', '.gemini'];
const RETIRED_MANAGED_FILES = [
  '.chuck/templates/github/mirror.yml',
  '.chuck/adapters/claude/settings.executor.json'
];
const IMMUTABLE_RUNTIME_FILES = new Set(RUNTIME_MANIFEST.immutableRuntimeFiles || [
  '.chuck/AGENTS.md',
  '.chuck/INDEX.md',
  '.chuck/manifest.json'
]);

/** Converte argumentos CLI simples em objeto. */
// Opções sem valor: `--execute=false` não pode chegar como o texto «false», que conta como verdadeiro.
const BOOLEAN_OPTIONS = new Set(['all', 'apply', 'cache', 'changed', 'collaborate', 'distribution', 'execute', 'external',
  'fetch', 'json', 'learnings', 'offline', 'prepare', 'required', 'status', 'strict']);

function parseArgs(argv) {
  const output = { _: [] };
  for (let index = 0; index < argv.length; index += 1) {
    const value = argv[index];
    if (!value.startsWith('--')) {
      output._.push(value);
      continue;
    }
    // `--risk=high` vale o mesmo que `--risk high`; ignorada, a opção deixava o perfil cair para `direct`.
    const [, key, inline] = /^--([^=]*)(?:=([\s\S]*))?$/.exec(value);
    if (inline !== undefined && BOOLEAN_OPTIONS.has(key)) {
      if (inline !== 'true' && inline !== 'false') throw new Error(`--${key} aceita só true ou false.`);
      output[key] = inline === 'true';
      continue;
    }
    const next = inline ?? argv[index + 1];
    if (inline !== undefined || (next && !next.startsWith('--'))) {
      // --test repete-se (uma suite por ocorrência); nas restantes opções vale a última.
      output[key] = key === 'test' && output[key] !== undefined ? [].concat(output[key], next) : next;
      if (inline === undefined) index += 1;
    } else {
      output[key] = true;
    }
  }
  return output;
}

/** Garante a existência de um diretório. */
function ensure(directory) {
  fs.mkdirSync(directory, { recursive: true });
}

/** Cria um timestamp seguro para nomes de pasta. */
function stamp() {
  return new Date().toISOString().replaceAll(':', '-');
}

/** Calcula SHA-256 de um ficheiro. */
function hash(file) {
  return crypto.createHash('sha256').update(fs.readFileSync(file)).digest('hex');
}

/** Lista ficheiros recursivamente, por ordem estável. */
function walk(root) {
  if (!fs.existsSync(root)) return [];
  const output = [];
  for (const entry of fs.readdirSync(root, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) {
    const target = path.join(root, entry.name);
    if (entry.isDirectory()) output.push(...walk(target));
    else if (entry.isFile()) output.push(target);
  }
  return output;
}

/** Copia um ficheiro criando o diretório de destino. */
function copy(source, target) {
  ensure(path.dirname(target));
  fs.copyFileSync(source, target);
}

/** Copia uma árvore, substituindo o destino quando indicado. */
function copyTree(source, target, replace = false) {
  if (replace && fs.existsSync(target)) fs.rmSync(target, { recursive: true, force: true });
  ensure(path.dirname(target));
  fs.cpSync(source, target, { recursive: true });
}

/** Normaliza um nome para slug seguro. */
function slugify(value) {
  const slug = String(value || '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()
    .replace(/[^a-z0-9]+/g, '-')
    .replace(/^-+|-+$/g, '');
  if (!slug || slug.length > 64) throw new Error('Nome inválido; usa até 64 caracteres alfanuméricos e hífenes.');
  return slug;
}

/** Encontra o template adjacente ou explicitamente indicado. */
function findTemplate(explicit) {
  const candidates = [
    explicit,
    process.env.CHUCK_PROJECT_TEMPLATE_PATH
  ].filter(Boolean);
  for (const candidate of candidates) {
    const resolved = path.resolve(candidate);
    if (fs.existsSync(path.join(resolved, '.chuck', 'manifest.json'))) return resolved;
  }
  return null;
}

/** Escolhe a pasta de backups sem poluir a raiz quando existe Git. */
function backupRoot(project, id) {
  const marker = path.join(project, '.git');
  let directory = fs.existsSync(marker) ? marker : null;
  // Num worktree ou submódulo o `.git` é um ficheiro que aponta para a pasta do Git.
  if (directory && !fs.statSync(marker).isDirectory()) {
    const found = runGit(project, ['rev-parse', '--absolute-git-dir']);
    directory = found.status === 0 ? found.stdout.trim() : null;
  }
  return directory
    ? path.join(directory, 'chuck-ai-toolkit', 'backups', id)
    : path.join(project, '.chuck-backups', id);
}

/** Guarda um ficheiro ou diretório antes de o alterar. */
function backup(project, relative, id) {
  const source = path.join(project, relative);
  if (!fs.existsSync(source)) return;
  const target = path.join(backupRoot(project, id), relative);
  ensure(path.dirname(target));
  fs.cpSync(source, target, { recursive: true });
}

/** Escapa texto para uma expressão regular. */
function regexEscape(value) {
  return value.replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
}

/** Insere ou atualiza apenas o bloco Chuck num ficheiro pessoal. */
function upsertBlock(target, block) {
  ensure(path.dirname(target));
  const current = fs.existsSync(target) ? fs.readFileSync(target, 'utf8') : '';
  if (fs.existsSync(target)) fs.copyFileSync(target, `${target}.chuck-backup-${stamp()}`);
  const expression = new RegExp(`${regexEscape(START)}[\\s\\S]*?${regexEscape(END)}\\s*`, 'g');
  const cleaned = current.replace(expression, '').trim();
  fs.writeFileSync(target, `${cleaned ? `${cleaned}\n\n` : ''}${block.trim()}\n`, 'utf8');
}

/** Devolve os ficheiros Chuck geridos dentro de `.chuck/`. */
function managedFiles() {
  return distributionFiles(path.join(TOOLKIT_ROOT, '.chuck')).map(relative => '.chuck/' + relative);
}

/** Constrói o lock determinístico do runtime distribuído. */
// O contrato do toolkit tem regras próprias; os outros projetos recebem o genérico.
function sourceFor(relative, destination) {
  const generic = path.join(TOOLKIT_ROOT, '.chuck', 'templates', 'AGENTS.project.md');
  return relative === '.chuck/AGENTS.md' && path.resolve(destination) !== path.resolve(TOOLKIT_ROOT) && fs.existsSync(generic)
    ? generic : path.join(TOOLKIT_ROOT, relative);
}

function runtimeLockFromToolkit(destination) {
  const files = {};
  for (const relative of managedFiles()) files[relative] = hash(sourceFor(relative, destination));
  return { version: VERSION, files };
}

/** Executa Git localmente sem alterar rede/remotes. */
function runGit(project, args) {
  return spawnSync('git', args, { cwd: project, encoding: 'utf8' });
}

/** Evita aplicar sync Chuck sobre trabalho local ou upstream conhecido em atraso. */
function assertSyncGitPreflight(project) {
  if (!fs.existsSync(path.join(project, '.git'))) return;
  const status = runGit(project, ['status', '--porcelain']);
  if (status.error?.code === 'ENOENT') throw new Error('Git indisponível para verificar o sync.');
  if (status.status !== 0) throw new Error(`Não foi possível validar Git antes do sync: ${status.stderr || status.stdout}`);
  if (String(status.stdout || '').trim()) {
    throw new Error('sync --apply requer working tree limpo. Faz commit/stash do trabalho do projeto e Pull antes de atualizar o runtime Chuck.');
  }

  const upstream = runGit(project, ['rev-parse', '--abbrev-ref', '--symbolic-full-name', '@{upstream}']);
  if (upstream.status !== 0) return;
  const divergence = runGit(project, ['rev-list', '--left-right', '--count', 'HEAD...@{upstream}']);
  if (divergence.status !== 0) return;
  const [aheadRaw, behindRaw] = String(divergence.stdout || '').trim().split(/\s+/);
  const behind = Number(behindRaw || 0);
  if (behind > 0) {
    throw new Error(`branch está ${behind} commit(s) atrás do upstream conhecido. Faz Pull antes de sync --apply para evitar stash/merge conflicts no runtime Chuck.`);
  }
}

/** Lê o lockfile de sincronização. */
function readLock(project) {
  const target = path.join(project, '.chuck', 'toolkit-lock.json');
  if (!fs.existsSync(target)) return { files: {} };
  try { return JSON.parse(fs.readFileSync(target, 'utf8')); }
  catch { return { files: {} }; }
}

/** Planeia apply/sync sem alterar o projeto. */
function planApply(project, mode, template) {
  const oldLock = readLock(project);
  const actions = [];
  const newLock = { version: VERSION, files: {} };

  for (const relative of managedFiles()) {
    const source = sourceFor(relative, project);
    const target = path.join(project, relative);
    const sourceHash = hash(source);
    newLock.files[relative] = sourceHash;

    if ((STATE_FILES.has(relative) || /^\.chuck\/(?:state|knowledge)\//.test(relative)) && fs.existsSync(target)) {
      actions.push({ type: 'preserve-state', relative, source, target });
      continue;
    }
    if (!fs.existsSync(target)) {
      actions.push({ type: 'create', relative, source, target });
      continue;
    }
    const targetHash = hash(target);
    if (targetHash === sourceHash || matchesHash(target, sourceHash)) {
      actions.push({ type: 'keep', relative, source, target });
      continue;
    }
    if (mode === 'sync' && IMMUTABLE_RUNTIME_FILES.has(relative)) {
      actions.push({ type: 'refresh-canonical', relative, source, target });
      continue;
    }
    const previous = oldLock.files?.[relative];
    if (mode === 'sync' && previous && matchesHash(target, previous)) {
      actions.push({ type: 'update', relative, source, target });
      continue;
    }
    actions.push({ type: 'candidate', relative, source, target });
  }

  for (const relative of RETIRED_MANAGED_FILES) {
    const target = path.join(project, relative);
    if (!fs.existsSync(target)) continue;
    if (relative.endsWith('settings.executor.json') && path.resolve(project) === path.resolve(TOOLKIT_ROOT)) continue;
    if (matchesHash(target, oldLock.files?.[relative])) actions.push({ type: 'retire', relative, target });
    else if (relative.endsWith('settings.executor.json')) actions.push({ type: 'private-local', relative, target });
  }

  const defaults = path.join(TOOLKIT_ROOT, '.chuck', 'templates', 'runtime-defaults');
  for (const source of walk(defaults)) {
    const relative = `.chuck/${path.relative(defaults, source).replaceAll('\\', '/')}`;
    const target = path.join(project, relative);
    actions.push({ type: fs.existsSync(target) ? 'preserve-state' : 'create', relative, source, target });
  }

  return { actions, newLock };
}

/** Mostra um plano legível. */
function printPlan(title, actions) {
  const labels = {
    create: 'CRIAR',
    update: 'ATUALIZAR',
    'refresh-canonical': 'REPOR CANÓNICO',
    candidate: 'CANDIDATO',
    keep: 'MANTER',
    'preserve-state': 'PRESERVAR ESTADO',
    'create-root': 'CRIAR RAIZ',
    'preserve-root': 'PRESERVAR RAIZ',
    retire: 'REMOVER OBSOLETO',
    'write-lock': 'GERAR LOCK',
    'exclude-private': 'EXCLUIR DA DISTRIBUIÇÃO (COM BACKUP)',
    'private-local': 'CONFIGURAÇÃO PRIVADA LOCAL — REVER ANTES DE PUBLICAR'
  };
  console.log(`\n${title}\n`);
  const counts = {};
  for (const action of actions) counts[action.type] = (counts[action.type] || 0) + 1;
  console.log(Object.entries(counts).map(([type, count]) => `${labels[type] || type}: ${count}`).join(' | '));
  for (const action of actions.filter(action => !['keep', 'preserve-state', 'preserve-root'].includes(action.type))) {
    console.log(`${labels[action.type] || action.type}: ${action.relative}`);
  }
}

/** Executa o plano apply/sync já calculado e mostrado; voltar a planear relê todos os ficheiros geridos. */
function executeApply(project, mode, { actions, newLock }) {
  const id = stamp();
  const previous = readLock(project);
  const candidateRoot = path.join(project, '.chuck', 'migration', 'candidates', id);

  for (const action of actions) {
    if (['create', 'update', 'refresh-canonical', 'create-root'].includes(action.type)) {
      if (action.type === 'update' || action.type === 'refresh-canonical') backup(project, action.relative, id);
      copy(action.source, action.target);
    } else if (action.type === 'candidate') {
      if (previous.files?.[action.relative]) newLock.files[action.relative] = previous.files[action.relative];
      else delete newLock.files[action.relative];
      copy(action.source, path.join(candidateRoot, action.relative));
    } else if (action.type === 'retire') {
      backup(project, action.relative, id);
      fs.rmSync(action.target, { recursive: true, force: true });
    }
  }

  ensure(path.join(project, '.chuck'));
  fs.writeFileSync(
    path.join(project, '.chuck', 'toolkit-lock.json'),
    `${JSON.stringify(newLock, null, 2)}\n`,
    'utf8'
  );
  activateEntrypoints(project, '.chuck', path.resolve(project) !== path.resolve(TOOLKIT_ROOT) || fs.existsSync(path.join(project, '.git')));
  printPlan('ALTERAÇÕES APLICADAS', actions);
  console.log(`\nBackup: ${backupRoot(project, id)}`);
  console.log('Revê as alterações na branch antes do merge.');
  if (mode === 'sync') console.log('Depois de validar, faz commit da atualização Chuck antes de Pull, checkout ou novo stash.');
}

/** Simula ou executa apply/sync. */
function applyCommand(project, mode, template, doApply) {
  const plan = planApply(project, mode, template);
  printPlan('SIMULAÇÃO — nada foi alterado', plan.actions);
  if (doApply) {
    if (mode === 'sync') assertSyncGitPreflight(project);
    executeApply(project, mode, plan);
  } else console.log('\nPara aplicar, repete com --apply.');
}

/** Extrai referências de caminhos markdown para auditoria. */
function extractRefs(text) {
  const refs = [];
  for (const match of text.matchAll(/`([^`]+)`/g)) {
    let value = match[1].trim();
    if (value.includes(' ') || value.includes('*') || value.includes('<') || value.includes('>')) continue;
    if (value.startsWith('.chuck/')) {
      refs.push(value.replace(/[.,;:]$/, ''));
    }
  }
  return refs;
}

/** Lê frontmatter YAML simples de uma skill. */
function readFrontmatter(file) {
  const text = fs.readFileSync(file, 'utf8');
  const match = text.match(/^---\r?\n([\s\S]*?)\r?\n---\r?\n/);
  if (!match) return null;
  const values = {};
  for (const line of match[1].split(/\r?\n/)) {
    const separator = line.indexOf(':');
    if (separator < 0) continue;
    values[line.slice(0, separator).trim()] = line.slice(separator + 1).trim().replace(/^['"]|['"]$/g, '');
  }
  return values;
}

/** Regenera o inventário compacto sem carregar os corpos das skills. */
function rebuildSkillsInventory(project) {
  const root = path.join(project, '.chuck', 'skills');
  const rows = [];
  if (fs.existsSync(root)) {
    for (const entry of fs.readdirSync(root, { withFileTypes: true }).sort((a, b) => a.name.localeCompare(b.name))) {
      if (!entry.isDirectory()) continue;
      const file = path.join(root, entry.name, 'SKILL.md');
      if (!fs.existsSync(file)) continue;
      const metadata = readFrontmatter(file) || {};
      const description = String(metadata.description || 'Descrição por completar').replaceAll('|', '\\|');
      rows.push(`| \`${entry.name}\` | ${description} |`);
    }
  }
  const content = [
    '# Inventário de skills',
    '',
    `As ${rows.length} skills vivem exclusivamente em \`.chuck/skills/\` e nunca devem ser todas`,
    'carregadas por defeito.',
    '',
    '| Skill | Finalidade principal |',
    '|---|---|',
    ...rows,
    '',
    'O routing canónico está em `.chuck/INDEX.md`. Skills novas só devem ser',
    'adicionadas ao INDEX quando precisarem de uma rota explícita; caso contrário, o',
    'agente pode localizá-las por nome e descrição quando a tarefa o justificar.',
    ''
  ].join('\n');
  const target = path.join(project, '.chuck', 'core', 'SKILLS.md');
  ensure(path.dirname(target));
  fs.writeFileSync(target, content, 'utf8');
}

/** A tabela de seleção só pode apontar para skills e MCPs que existem; skills sem rota são avisadas. */
function auditRouting(project) {
  const issues = [];
  const warnings = [];
  const file = path.join(project, '.chuck', 'skills', 'routing.json');
  if (!fs.existsSync(file)) return { issues, warnings };
  let rules;
  let known;
  try {
    rules = JSON.parse(fs.readFileSync(file, 'utf8')).rules;
    known = new Set(JSON.parse(fs.readFileSync(path.join(project, '.chuck', 'integrations', 'registry.json'), 'utf8')).integrations.filter(item => String(item.kind).includes('mcp')).map(item => item.id));
    if (!Array.isArray(rules)) throw new Error('sem lista de regras');
  } catch (error) {
    return { issues: [`ROUTING INVÁLIDO: ${error.message}`], warnings };
  }
  const routed = new Set();
  const texts = value => value === undefined || (Array.isArray(value) && value.every(item => typeof item === 'string'));
  for (const [position, rule] of rules.entries()) {
    if (typeof rule?.id !== 'string' || !rule.id || !['words', 'skills', 'domains', 'intents', 'mcps'].every(key => texts(rule[key]))) {
      issues.push(`ROUTING: regra ${position + 1} mal formada (id e listas de texto)`);
      continue;
    }
    for (const name of rule.skills || []) {
      routed.add(name);
      if (!/^[a-z0-9-]{1,64}$/.test(name) || !fs.existsSync(path.join(project, '.chuck', 'skills', name, 'SKILL.md'))) issues.push(`ROUTING: skill inexistente ${name} (${rule.id})`);
    }
    for (const name of rule.mcps || []) if (!known.has(name)) issues.push(`ROUTING: MCP fora do catálogo ${name} (${rule.id})`);
  }
  const orphans = fs.readdirSync(path.join(project, '.chuck', 'skills'), { withFileTypes: true })
    .filter(entry => entry.isDirectory() && !routed.has(entry.name)).map(entry => entry.name);
  if (orphans.length) warnings.push(`ROUTING: skills sem rota: ${orphans.join(', ')}`);
  return { issues, warnings };
}

/** Audita estrutura, versões, referências, skills e adaptador Claude. */
function audit(project) {
  const required = [
    '.chuck/AGENTS.md',
    '.chuck/INDEX.md',
    '.chuck/core/ORCHESTRATOR.md',
    '.chuck/state/TODO.md',
    '.chuck/state/HANDOFF.md',
    '.chuck/state/LESSONS.md',
    '.chuck/state/DECISIONS.md',
    '.chuck/state/EVIDENCE.md',
    '.chuck/adapters/claude/plugin/.claude-plugin/plugin.json',
    '.chuck/adapters/claude/plugin/hooks/hooks.json',
    '.chuck/adapters/claude/plugin/scripts/session-start.mjs',
    '.chuck/adapters/claude/plugin/scripts/safety-guard.mjs',
    '.chuck/adapters/claude/plugin/scripts/project-hooks.mjs',
    '.chuck/adapters/claude/plugin/scripts/output-profile.mjs',
    '.chuck/knowledge/SCHEMA.md',
    '.chuck/knowledge/SOURCES.yml',
    '.chuck/knowledge/INDEX.md',
    '.chuck/knowledge/GRAPH.json',
    '.chuck/integrations/registry.json',
    '.chuck/tools/validate-claude-plugin.mjs'
  ];
  const issues = required
    .filter(relative => !fs.existsSync(path.join(project, relative)))
    .map(relative => `EM FALTA: ${relative}`);
  const warnings = [];

  for (const relative of ROOT_AGENT_FILES) {
    const target = path.join(project, relative);
    if (!fs.existsSync(target)) continue;
    const text = fs.readFileSync(target, 'utf8');
    if ((text.includes(START) && text.includes(END)) || text.includes('<!-- WELLS AI TOOLKIT START -->')) issues.push(`BLOCO DE RUNTIME NA RAIZ: ${relative}`);
    else warnings.push(`CONFIGURAÇÃO EXTERNA PRESERVADA NA RAIZ: ${relative}`);
  }
  for (const relative of PROVIDER_ROOTS) {
    if (fs.existsSync(path.join(project, relative))) warnings.push(`CONFIGURAÇÃO NATIVA EXTERNA PRESERVADA: ${relative}`);
  }

  const countDirectories = relative => fs.existsSync(path.join(project, relative))
    ? fs.readdirSync(path.join(project, relative), { withFileTypes: true }).filter(entry => entry.isDirectory()).length
    : 0;
  const countMarkdown = relative => fs.existsSync(path.join(project, relative))
    ? fs.readdirSync(path.join(project, relative), { withFileTypes: true }).filter(entry => entry.isFile() && entry.name.endsWith('.md')).length
    : 0;

  const counts = {
    skills: countDirectories('.chuck/skills'),
    roles: countMarkdown('.chuck/roles'),
    policies: countMarkdown('.chuck/policies'),
    workflows: countMarkdown('.chuck/workflows'),
    knowledgePages: walk(path.join(project, '.chuck', 'knowledge', 'pages')).filter(file => file.endsWith('.md') && path.basename(file).toLowerCase() !== 'readme.md').length
  };
  let expectedCounts = {};
  try { expectedCounts = JSON.parse(fs.readFileSync(path.join(project, '.chuck', 'manifest.json'), 'utf8')).counts || {}; }
  catch (error) { issues.push(`FICHEIRO INVÁLIDO: .chuck/manifest.json (${error.message})`); }
  for (const key of ['skills', 'roles', 'policies', 'workflows']) {
    const expected = Number(expectedCounts[key] || 0);
    if (expected && counts[key] < expected) issues.push(`${key.toUpperCase()} INCOMPLETOS: ${counts[key]}/${expected}`);
    if (expected && counts[key] !== expected) warnings.push(`CONTAGEM ${key}: ${counts[key]} (manifest: ${expected})`);
  }

  const runtimeLock = readLock(project);
  for (const relative of IMMUTABLE_RUNTIME_FILES) {
    const target = path.join(project, relative);
    const expectedHash = runtimeLock.files?.[relative];
    if (!fs.existsSync(target) || !expectedHash) continue;
    if (!matchesHash(target, expectedHash)) {
      issues.push(`RUNTIME CANÓNICO ALTERADO LOCALMENTE: ${relative}. Usa PROJECT_CONTEXT.md/COMMANDS.md/extensões para personalização e executa sync para repor o runtime.`);
    }
  }

  const agentsPath = path.join(project, '.chuck', 'AGENTS.md');
  const agents = fs.existsSync(agentsPath) ? fs.readFileSync(agentsPath, 'utf8') : '';
  const agentsWords = agents.trim().split(/\s+/).filter(Boolean).length;
  if (agentsWords > 650) issues.push(`.chuck/AGENTS.md excessivo: ${agentsWords}/650 palavras`);

  for (const relative of ['.chuck/AGENTS.md', '.chuck/INDEX.md']) {
    const target = path.join(project, relative);
    if (!fs.existsSync(target)) continue;
    for (const reference of extractRefs(fs.readFileSync(target, 'utf8'))) {
      if (!fs.existsSync(path.join(project, reference))) issues.push(`REFERÊNCIA INVÁLIDA em ${relative}: ${reference}`);
    }
  }

  const skillsRoot = path.join(project, '.chuck', 'skills');
  if (fs.existsSync(skillsRoot)) {
    for (const entry of fs.readdirSync(skillsRoot, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;
      const skill = path.join(skillsRoot, entry.name, 'SKILL.md');
      if (!fs.existsSync(skill)) {
        issues.push(`SKILL.md EM FALTA: .chuck/skills/${entry.name}/SKILL.md`);
        continue;
      }
      const frontmatter = readFrontmatter(skill);
      if (!frontmatter) issues.push(`FRONTMATTER EM FALTA: .chuck/skills/${entry.name}/SKILL.md`);
      else {
        if ((frontmatter.name || entry.name) !== entry.name) issues.push(`NOME DA SKILL DIVERGENTE: ${entry.name}`);
        if (!frontmatter.description) issues.push(`DESCRIÇÃO EM FALTA: ${entry.name}`);
      }
    }
  }

  const routing = auditRouting(project);
  issues.push(...routing.issues);
  warnings.push(...routing.warnings);

  const pluginValidation = spawnSync(process.execPath, [path.join(project, '.chuck', 'tools', 'validate-claude-plugin.mjs'), path.join(project, '.chuck', 'adapters', 'claude', 'plugin')], { encoding: 'utf8' });
  if (pluginValidation.status !== 0) issues.push(`PLUGIN CLAUDE INVÁLIDO: ${pluginValidation.error?.message || pluginValidation.stderr || pluginValidation.stdout}`);

  const versionFiles = [
    ['.chuck/manifest.json', value => JSON.parse(value).version],
    ['.chuck/adapters/claude/plugin/.claude-plugin/plugin.json', value => JSON.parse(value).version]
  ];
  const packagePath = path.join(project, 'package.json');
  if (fs.existsSync(packagePath)) {
    try {
      const packageData = JSON.parse(fs.readFileSync(packagePath, 'utf8'));
      if (packageData.name === 'chuck-ai-toolkit') versionFiles.push(['package.json', value => JSON.parse(value).version]);
    } catch (error) {
      issues.push(`FICHEIRO INVÁLIDO: package.json (${error.message})`);
    }
  }
  for (const [relative, parse] of versionFiles) {
    const target = path.join(project, relative);
    if (!fs.existsSync(target)) continue;
    try {
      const value = parse(fs.readFileSync(target, 'utf8'));
      if (value !== VERSION) issues.push(`VERSÃO DIVERGENTE em ${relative}: ${value} != ${VERSION}`);
    } catch (error) {
      issues.push(`FICHEIRO INVÁLIDO: ${relative} (${error.message})`);
    }
  }

  const knowledge = auditKnowledge(project);
  for (const issue of knowledge.issues) issues.push(`KNOWLEDGE: ${issue}`);
  for (const warning of knowledge.warnings) warnings.push(`KNOWLEDGE: ${warning}`);
  for (const issue of auditIntegrations(project)) issues.push(`INTEGRAÇÃO: ${issue}`);

  const canonical = ['core', 'skills', 'workflows', 'roles', 'policies', 'ops', 'mcp'];
  const seen = new Map();
  for (const directory of canonical) {
    for (const file of walk(path.join(project, '.chuck', directory))) {
      const digest = hash(file);
      const relative = path.relative(project, file).replaceAll('\\', '/');
      if (seen.has(digest)) issues.push(`DUPLICADO EXATO: ${seen.get(digest)} = ${relative}`);
      else seen.set(digest, relative);
    }
  }

  if (issues.length) {
    console.error(issues.join('\n'));
    process.exitCode = 1;
    return;
  }
  console.log(JSON.stringify({ ok: true, version: VERSION, counts, agentsWords, warnings }, null, 2));
}

/** Prepara os dois destinos a partir do mesmo pacote genérico e enumera consumidores locais. */
const statusFile = () => path.join(TOOLKIT_ROOT, '.local', 'distributions', 'status.json');

function readStatus() {
  try { return JSON.parse(fs.readFileSync(statusFile(), 'utf8')); }
  catch { return null; }
}

function writeStatus(status) {
  ensure(path.dirname(statusFile()));
  fs.writeFileSync(statusFile(), JSON.stringify({ ...status, updatedAt: new Date().toISOString() }, null, 2) + '\n');
}

/** Digest do material distribuível atual, para saber se a preparação registada ainda é a vigente. */
function sourceDigest(lock) {
  return crypto.createHash('sha256').update(JSON.stringify(lock)).digest('hex').slice(0, 12);
}

/** Confirma no remoto de cada checkout de distribuição se o runtime preparado já está publicado. */
function distributionStatus(args) {
  const source = runtimeLockFromToolkit(path.join(TOOLKIT_ROOT, '.local', 'distributions', 'generic'));
  const digest = sourceDigest(source);
  const previous = readStatus();
  const current = previous?.digest === digest ? previous : { runtimeVersion: VERSION, digest, state: 'pending' };
  const root = path.join(TOOLKIT_ROOT, '.local', 'distributions', 'checkouts');
  const officials = ['Chuck_AI_Toolkit', 'Chuck_Project_Template'];
  // Contam para o estado global os destinos oficiais e os consumidores do inventário; o resto é informativo.
  let inventory = [];
  try { inventory = JSON.parse(fs.readFileSync(path.join(root, '..', 'consumer-checkouts.json'), 'utf8')).map(item => item.name); }
  catch { /* Sem inventário: só os destinos oficiais. */ }
  const required = new Set([...officials, ...inventory]);
  const names = new Set(required);
  if (fs.existsSync(root)) for (const entry of fs.readdirSync(root, { withFileTypes: true })) if (entry.isDirectory()) names.add(entry.name);
  const destinations = [...names].sort().map(name => {
    const directory = path.join(root, name);
    if (!fs.existsSync(path.join(directory, '.git'))) return { name, state: 'unverified', reason: 'sem checkout' };
    const upstream = upstreamState(directory, { offline: Boolean(args.offline), fetch: Boolean(args.fetch) });
    if (upstream.state !== 'confirmed') return { name, state: 'unverified', reason: 'remoto ' + upstream.state };
    const url = git(directory, ['config', '--get', `remote.${upstream.remote}.url`]).stdout.trim().replace(/[/\\]+$/, '').replace(/\.git$/i, '');
    if (url.split(/[/\\:]/).pop().toLowerCase() !== name.toLowerCase()) return { name, state: 'unverified', reason: 'remoto de outro repositório' };
    let lock;
    try { lock = JSON.parse(git(directory, ['show', upstream.remoteSha + ':.chuck/toolkit-lock.json']).stdout); }
    catch { return { name, state: 'outdated', commit: upstream.remoteSha, reason: 'sem lock publicado' }; }
    // Os destinos oficiais exigem tudo; nos consumidores as extensões são personalizações preservadas.
    const found = publishedDifferences(directory, upstream.remoteSha, source.files);
    const official = officials.includes(name);
    const differing = official ? [...found.differing, ...found.customised] : found.differing;
    // O pacote do Toolkit na raiz anuncia a versão do runtime: publicado com outra, o `audit` recusa-o.
    let stale = null;
    // Ausente e ilegível não são o mesmo: sem ler o ficheiro, o destino fica por verificar.
    const unreadable = { name, state: 'unverified', reason: 'package.json ilegível' };
    const listed = name === 'Chuck_AI_Toolkit' && git(directory, ['ls-tree', '--name-only', upstream.remoteSha, '--', 'package.json']);
    if (listed && listed.status !== 0) return unreadable;
    if (listed && listed.stdout.trim()) {
      const shown = git(directory, ['show', upstream.remoteSha + ':package.json']);
      if (shown.status !== 0) return unreadable;
      try {
        const data = JSON.parse(shown.stdout);
        if (data.name === 'chuck-ai-toolkit' && data.version !== source.version) stale = 'package.json com outra versão';
      } catch { stale = 'package.json inválido'; }
    }
    const published = lock.version === source.version && !differing.length && !stale;
    return {
      name, state: published ? 'published' : 'outdated', commit: upstream.remoteSha, version: lock.version,
      differingCount: differing.length, ...(stale && { reason: stale })
    };
  });
  const published = destinations.every(item => !required.has(item.name) || item.state === 'published');
  const state = published ? 'published' : current.state === 'published' ? 'prepared' : current.state;
  if (!args.offline) writeStatus({ ...current, state, destinations });
  console.log(JSON.stringify({ runtimeVersion: VERSION, digest, state, destinations }, null, 2));
}

/** Prepara os pacotes; uma falha fica registada e a execução seguinte retoma. */
function prepareDistribution(changedOnly = false) {
  try {
    buildDistribution(changedOnly);
  } catch (error) {
    const digest = sourceDigest(runtimeLockFromToolkit(path.join(TOOLKIT_ROOT, '.local', 'distributions', 'generic')));
    writeStatus({ runtimeVersion: VERSION, digest, state: 'failed', error: String(error.message).slice(0, 2000) });
    throw error;
  }
}

function packageName(name, digest) {
  return path.join(TOOLKIT_ROOT, '.local', 'distributions', name + '-' + VERSION + '-' + digest);
}

function completePackage(destination, lock) {
  const packaged = readLock(destination) || {};
  return packaged.version === lock.version && Object.keys(packaged.files || {}).length === Object.keys(lock.files).length &&
    Object.entries(lock.files).every(([relative, expected]) => packaged.files[relative] === expected &&
      fs.existsSync(path.join(destination, relative)) && matchesHash(path.join(destination, relative), expected));
}

/** Só dispensa a preparação quando o estado registado e os pacotes continuam válidos. */
function preparationCurrent() {
  const lock = runtimeLockFromToolkit(path.join(TOOLKIT_ROOT, '.local', 'distributions', 'generic'));
  const digest = sourceDigest(lock);
  const status = readStatus();
  return status?.digest === digest && ['prepared', 'published'].includes(status.state) &&
    ['Chuck_AI_Toolkit', 'Chuck_Project_Template'].every(name => completePackage(packageName(name, digest), lock));
}

function buildDistribution(changedOnly) {
  const sourceLock = runtimeLockFromToolkit(TOOLKIT_ROOT);
  const previous = readLock(TOOLKIT_ROOT);
  if (changedOnly && sourceLock.version === previous.version &&
      Object.keys(sourceLock.files).length === Object.keys(previous.files || {}).length &&
      Object.keys(sourceLock.files).every(file => matchesHash(path.join(TOOLKIT_ROOT, file), previous.files?.[file])) &&
      preparationCurrent()) return;
  const local = path.join(TOOLKIT_ROOT, '.local', 'distributions');
  const lock = runtimeLockFromToolkit(path.join(local, 'generic'));
  const digest = sourceDigest(lock);
  ensure(local);
  for (const name of ['Chuck_AI_Toolkit', 'Chuck_Project_Template']) {
    const destination = packageName(name, digest);
    // Um pacote incompleto é material gerado nesta pasta: reconstrói-se.
    if (fs.existsSync(destination) && !completePackage(destination, lock)) fs.rmSync(destination, { recursive: true, force: true });
    if (!fs.existsSync(destination)) {
      const result = spawnSync(process.execPath, [path.join(TOOLKIT_ROOT, '.chuck/tools/chuck-layout.mjs'), 'pack', destination, '--apply'], { encoding: 'utf8' });
      if (result.status !== 0) throw new Error(result.error?.message || result.stderr || 'Falha ao preparar distribuição');
    }
    if (!completePackage(destination, lock)) throw new Error('Conteúdo da distribuição divergente: ' + destination);
    const result = spawnSync(process.execPath, [TOOL_FILE, 'audit', '--project', destination], { encoding: 'utf8' });
    if (result.status !== 0) throw new Error(result.error?.message || result.stderr || 'Distribuição inválida');
    const scanner = path.join(TOOLKIT_ROOT, 'scripts', 'check_publish.py');
    if (fs.existsSync(scanner)) {
      let scan = spawnSync('python', [scanner, '--root', destination], { encoding: 'utf8' });
      if (scan.error?.code === 'ENOENT') scan = spawnSync('python3', [scanner, '--root', destination], { encoding: 'utf8' });
      if (scan.status !== 0) throw new Error(scan.error?.message || scan.stdout || scan.stderr || 'Scanner de publicação indisponível');
    }
    console.log(destination);
  }
  const common = runGit(TOOLKIT_ROOT, ['rev-parse', '--git-common-dir']);
  const checkout = common.status === 0 ? path.dirname(path.resolve(TOOLKIT_ROOT, common.stdout.trim())) : TOOLKIT_ROOT;
  const repositories = path.resolve(process.env.CHUCK_REPOS_PATH || path.dirname(checkout));
  const projects = new Map();
  // Prefer existing isolated distribution checkouts to potentially divergent working copies.
  for (const directory of [repositories, path.join(local, 'checkouts')]) {
    if (!fs.existsSync(directory)) continue;
    for (const entry of fs.readdirSync(directory, { withFileTypes: true })) {
      const project = path.join(directory, entry.name);
      if (entry.isDirectory() && project !== checkout && project !== TOOLKIT_ROOT &&
          fs.existsSync(path.join(project, '.git'))) projects.set(entry.name, project);
    }
  }
  const consumers = [];
  for (const [name, project] of projects) {
    if (['Chuck_AI_Toolkit', 'Chuck_Project_Template'].includes(name)) continue;
    if (!fs.existsSync(path.join(project, '.chuck/manifest.json'))) {
      if (['.agents', '.wells'].some(name => fs.existsSync(path.join(project, name)))) {
        consumers.push({ project: name, status: 'legacy', reason: 'Confirmar upstream antes de migrar' });
      }
      continue;
    }
    try {
      const plan = planApply(project, 'sync', null);
      const changes = plan.actions.filter(action => !['keep', 'preserve-state'].includes(action.type))
        .map(({ type, relative }) => ({ type, relative }));
      let gitReady = true;
      try { assertSyncGitPreflight(project); } catch { gitReady = false; }
      consumers.push({ project: name, gitReady, changes });
    } catch (error) {
      consumers.push({ project: name, status: 'pending', reason: error.code || 'inspection failed' });
    }
  }
  fs.writeFileSync(path.join(local, 'consumers-' + VERSION + '-' + digest + '.json'), JSON.stringify(consumers, null, 2) + '\n');
  console.log('Planos de consumidores locais: ' + consumers.length);
  fs.writeFileSync(path.join(TOOLKIT_ROOT, '.chuck/toolkit-lock.json'), JSON.stringify(sourceLock, null, 2) + '\n');
  writeStatus({ runtimeVersion: VERSION, digest, state: 'prepared' });
}

/** Atualiza a cópia do runtime no Project Template. */
function refreshTemplate(template, doApply, forDistribution = false) {
  if (!template) throw new Error('Indica --template.');
  const origin = runGit(template, ['config', '--get', 'remote.origin.url']);
  forDistribution ||= origin.status === 0 && /(?:[/:])(?:Chuck_AI_Toolkit|Chuck_Project_Template)(?:\.git)?$/i.test(origin.stdout.trim());
  const actions = [];
  const previous = readLock(template);
  const id = stamp();
  for (const relative of managedFiles()) {
    const source = sourceFor(relative, template);
    const target = path.join(template, relative);
    const preserve = (STATE_FILES.has(relative) || /^\.chuck\/(?:state|knowledge)\//.test(relative)) && fs.existsSync(target);
    let type = 'create';
    if (preserve) type = 'preserve-state';
    else if (fs.existsSync(target)) {
      if (matchesHash(target, hash(source))) type = 'keep';
      else if (matchesHash(target, previous.files?.[relative] || '')) type = 'update';
      else type = 'candidate';
    }
    actions.push({ type, relative, source, target });
  }
  for (const relative of RETIRED_MANAGED_FILES) {
    const target = path.join(template, relative);
    if (!fs.existsSync(target)) continue;
    if (relative.endsWith('settings.executor.json')) actions.push({ type: forDistribution ? 'exclude-private' : 'private-local', relative });
    else if (matchesHash(target, previous.files?.[relative])) actions.push({ type: 'remove-retired', relative });
  }
  const defaults = path.join(TOOLKIT_ROOT, '.chuck', 'templates', 'runtime-defaults');
  const genericDefaults = new Set();
  for (const source of walk(defaults)) {
    const relative = '.chuck/' + path.relative(defaults, source).split(path.sep).join('/');
    genericDefaults.add(relative);
    const target = path.join(template, relative);
    const type = !fs.existsSync(target) ? 'create' : forDistribution && !matchesHash(target, hash(source)) ? 'update' : 'preserve-state';
    actions.push({ type, relative, source, target });
  }
  if (forDistribution) {
    for (const file of walk(path.join(template, '.chuck'))) {
      const relative = path.relative(template, file).split(path.sep).join('/');
      if (!distributable(relative) && !genericDefaults.has(relative) &&
          relative !== '.chuck/toolkit-lock.json' && !actions.some(action => action.relative === relative)) {
        actions.push({ type: 'exclude-private', relative });
      }
    }
  }
  // O pacote do Toolkit na raiz anuncia a versão do runtime; o `audit` desse repositório confronta-as.
  const rootPackage = path.join(template, 'package.json');
  // Com o manifesto em conflito fica o antigo: o pacote não pode anunciar a versão nova.
  const manifestHeld = actions.some(action => action.relative === '.chuck/manifest.json' && action.type === 'candidate');
  if (forDistribution && !manifestHeld && fs.existsSync(rootPackage)) {
    if (fs.lstatSync(rootPackage).isSymbolicLink()) throw new Error('package.json do Toolkit é uma ligação simbólica; não se escreve através dela.');
    const data = JSON.parse(fs.readFileSync(rootPackage, 'utf8'));
    if (data.name === 'chuck-ai-toolkit' && data.version !== VERSION) actions.push({ type: 'update-version', relative: 'package.json' });
  }
  actions.push({ type: 'write-lock', relative: '.chuck/toolkit-lock.json' });
  printPlan('SYNC DO TEMPLATE', actions);
  if (!doApply) {
    console.log('\nPara aplicar, repete com --apply.');
    return;
  }
  assertSyncGitPreflight(template);
  const candidateRoot = path.join(template, '.chuck', 'migration', 'candidates', id);
  for (const action of actions) {
    if (['preserve-state', 'keep', 'private-local'].includes(action.type)) continue;
    if (action.type === 'candidate') { copy(action.source, path.join(candidateRoot, action.relative)); continue; }
    if (action.type === 'exclude-private' || action.type === 'remove-retired') {
      backup(template, action.relative, id);
      fs.unlinkSync(path.join(template, action.relative));
    }
    else if (action.type === 'update-version') {
      backup(template, action.relative, id);
      const target = path.join(template, action.relative);
      const text = fs.readFileSync(target, 'utf8');
      const data = { ...JSON.parse(text), version: VERSION };
      const eol = text.includes('\r\n') ? '\r\n' : '\n';
      fs.writeFileSync(target, JSON.stringify(data, null, 2).replaceAll('\n', eol) + eol, 'utf8');
    }
    else if (action.type === 'write-lock') {
      const lockTarget = path.join(template, action.relative);
      ensure(path.dirname(lockTarget));
      const lock = runtimeLockFromToolkit(template);
      for (const candidate of actions.filter(item => item.type === 'candidate' || (item.type === 'preserve-state' && item.relative.startsWith('.chuck/extensions/')))) {
        if (previous.files?.[candidate.relative]) lock.files[candidate.relative] = previous.files[candidate.relative];
        else delete lock.files[candidate.relative];
      }
      fs.writeFileSync(lockTarget, `${JSON.stringify(lock, null, 2)}\n`, 'utf8');
    } else {
      if (action.type === 'update') backup(template, action.relative, id);
      copy(action.source, action.target);
    }
  }
  activateEntrypoints(template, '.chuck', true);
  console.log('\nTemplate atualizado. A versão da aplicação no ficheiro raiz VERSION foi preservada.');
}

/** Cria uma extensão Chuck sem a ativar implicitamente. */
function addExtension(project, args, doApply) {
  const type = String(args.type || '').toLowerCase();
  const name = slugify(args.name);
  const description = String(args.description || '').trim();
  if (!['skill', 'hook', 'plugin'].includes(type)) throw new Error('Usa --type skill, hook ou plugin.');
  if (!description) throw new Error('Indica --description.');

  let files = [];
  if (type === 'skill') {
    files = [{
      relative: `.chuck/skills/${name}/SKILL.md`,
      content: `---\nname: ${name}\ndescription: ${description}\n---\n\n# ${name}\n\n## Objetivo\n\n${description}\n\n## Processo\n\n1. Confirmar o âmbito e o contexto necessário.\n2. Aplicar a alteração mínima coerente com o projeto.\n3. Validar com evidência real.\n4. Comunicar resultado, limitações e próximo passo.\n`
    }];
  } else if (type === 'hook') {
    const events = String(args.event || 'PostToolUse').split(',').map(value => value.trim()).filter(Boolean);
    files = [
      {
        relative: `.chuck/extensions/hooks/${name}/hook.json`,
        content: `${JSON.stringify({
          name,
          description,
          enabled: false,
          events,
          matcher: String(args.matcher || ''),
          handler: 'handler.mjs',
          priority: 100,
          timeoutMs: 5000,
          failureMode: 'warn'
        }, null, 2)}\n`
      },
      {
        relative: `.chuck/extensions/hooks/${name}/handler.mjs`,
        content: `#!/usr/bin/env node\n/** ${description} */\n\nlet input = '';\nfor await (const chunk of process.stdin) input += chunk;\nconst event = input ? JSON.parse(input) : {};\n// Implementar e testar antes de ativar. Não produzir output quando não há decisão/contexto.\nvoid event;\n`
      }
    ];
  } else {
    files = [
      {
        relative: `.chuck/extensions/plugins/${name}/manifest.json`,
        content: `${JSON.stringify({ name, description, version: '0.1.0', enabled: false }, null, 2)}\n`
      },
      {
        relative: `.chuck/extensions/plugins/${name}/README.md`,
        content: `# ${name}\n\n${description}\n\nA extensão começa desativada. Rever permissões, dependências e impacto de contexto antes de ativar.\n`
      }
    ];
  }

  console.log(doApply ? '\nEXTENSÃO — plano a aplicar\n' : '\nSIMULAÇÃO DE EXTENSÃO — nada foi alterado\n');
  for (const file of files) console.log(`CRIAR: ${file.relative}`);
  if (!doApply) {
    console.log('\nPara aplicar, repete com --apply.');
    return;
  }
  for (const file of files) {
    const target = path.join(project, file.relative);
    if (fs.existsSync(target)) throw new Error(`Já existe: ${file.relative}`);
    ensure(path.dirname(target));
    fs.writeFileSync(target, file.content, 'utf8');
  }
  if (type === 'skill') rebuildSkillsInventory(project);
  console.log('\nExtensão criada. Atualiza `.chuck/INDEX.md` apenas se a nova capacidade tiver routing próprio.');
}

/** Ativa ou desativa hooks/plugins explicitamente, com simulação por defeito. */
function setExtensionState(project, args, enabled, doApply) {
  const type = String(args.type || '').toLowerCase();
  const name = slugify(args.name);
  if (!['hook', 'plugin'].includes(type)) throw new Error('Usa --type hook ou plugin.');
  const relative = type === 'hook'
    ? `.chuck/extensions/hooks/${name}/hook.json`
    : `.chuck/extensions/plugins/${name}/manifest.json`;
  const target = path.join(project, relative);
  if (!fs.existsSync(target)) throw new Error(`Extensão inexistente: ${relative}`);
  const action = enabled ? 'ATIVAR' : 'DESATIVAR';
  console.log(`\n${doApply ? action : `SIMULAR ${action}`}: ${relative}`);
  if (!doApply) {
    console.log('Para aplicar, repete com --apply.');
    return;
  }
  const data = JSON.parse(fs.readFileSync(target, 'utf8'));
  data.enabled = enabled;
  fs.writeFileSync(target, `${JSON.stringify(data, null, 2)}\n`, 'utf8');
  console.log(`Extensão ${enabled ? 'ativada' : 'desativada'}.`);
}

/** Executa um comando Claude no perfil pessoal indicado. */
function runClaude(argumentsList) {
  const executable = String(process.env.CHUCK_CLAUDE_BIN || 'claude');
  const result = spawnSync(executable, argumentsList, {
    encoding: 'utf8',
    env: { ...process.env, HOME: USER_HOME, USERPROFILE: USER_HOME }
  });
  if (result.error?.code === 'ENOENT') return { available: false, status: null, stdout: '', stderr: result.error.message };
  return { available: true, status: result.status, stdout: result.stdout || '', stderr: result.stderr || '' };
}

/** Gera uma marketplace Claude local e versionada no perfil pessoal. */
function prepareClaudeMarketplace() {
  const marketplace = path.join(USER_HOME, '.chuck-ai', 'claude-marketplace');
  const pluginTarget = path.join(marketplace, 'plugins', 'chuck-runtime');
  copyTree(path.join(TOOLKIT_ROOT, '.chuck', 'adapters', 'claude', 'plugin'), pluginTarget, true);
  ensure(path.join(marketplace, '.claude-plugin'));
  const manifest = {
    name: 'chuck-ai',
    owner: { name: 'Emanuel Ferreira (@emanuwells)' },
    description: 'Integração pessoal Chuck para Claude Code.',
    version: VERSION,
    plugins: [{
      name: 'chuck-runtime',
      source: './plugins/chuck-runtime',
      description: 'Routing, output profiles, guards e hooks Chuck.',
      version: VERSION,
      license: 'SEE LICENSE IN PROJECT'
    }]
  };
  fs.writeFileSync(path.join(marketplace, '.claude-plugin', 'marketplace.json'), `${JSON.stringify(manifest, null, 2)}\n`, 'utf8');
  return marketplace;
}

/** Plugin no âmbito do utilizador; `undefined` quando o CLI não responde e `null` quando confirma que não existe. */
function installedClaudePlugin(id) {
  const listed = runClaude(['plugin', 'list', '--json']);
  if (listed.status !== 0) return undefined;
  try {
    return JSON.parse(listed.stdout).find(item => item.id === id && item.scope === 'user') || null;
  } catch {
    return undefined;
  }
}

/** Ficheiros de um plugin, sem as marcas que o Claude CLI deixa na cópia instalada. */
function pluginFiles(directory) {
  return fs.readdirSync(directory, { recursive: true }).map(String)
    .filter(name => !/^\.(?:orphaned_at|in_use)/.test(name) && fs.statSync(path.join(directory, name)).isFile()).sort();
}

/** A cópia instalada tem exatamente os ficheiros da origem, com o mesmo conteúdo. */
function samePlugin(source, installed) {
  if (!fs.existsSync(installed)) return false;
  const files = pluginFiles(source);
  return pluginFiles(installed).join('\n') === files.join('\n')
    && files.every(name => fs.readFileSync(path.join(source, name)).equals(fs.readFileSync(path.join(installed, name))));
}

/** Instala ou atualiza o plugin Claude e só o dá por configurado depois de o confirmar. */
function installClaudePlugin(marketplace) {
  const id = 'chuck-runtime@chuck-ai';
  const step = (argumentsList, failure, tolerated) => {
    const result = runClaude(argumentsList);
    if (result.status !== 0 && !tolerated?.test(`${result.stdout}\n${result.stderr}`)) throw new Error(`${failure}: ${result.stderr || result.stdout}`);
  };
  step(['plugin', 'marketplace', 'add', marketplace, '--scope', 'user'], 'Falha ao adicionar marketplace Claude', /already|exists|registered/i);
  // `install` não muda um plugin já instalado: quem o atualiza é o `update`.
  step(['plugin', 'marketplace', 'update', 'chuck-ai'], 'Falha ao atualizar marketplace Claude');
  step(['plugin', 'install', id], 'Falha ao instalar plugin Claude', /already|installed|enabled/i);
  step(['plugin', 'update', id], 'Falha ao atualizar plugin Claude');

  const source = path.join(marketplace, 'plugins', 'chuck-runtime');
  const stale = item => item?.installPath && !samePlugin(source, item.installPath);
  let plugin = installedClaudePlugin(id);
  // Com a mesma versão o `update` não copia ficheiros alterados.
  if (plugin?.version === VERSION && stale(plugin)) {
    step(['plugin', 'uninstall', id, '--keep-data'], 'Falha ao reinstalar plugin Claude');
    step(['plugin', 'install', id], 'Falha ao reinstalar plugin Claude');
    plugin = installedClaudePlugin(id);
    if (stale(plugin)) throw new Error(`Plugin Claude ${VERSION} instalado com ficheiros diferentes da origem: ${plugin.installPath}`);
  }
  if (plugin === undefined) {
    console.log(`POR CONFIRMAR: o Claude CLI não indicou a versão instalada. Verifica com \`claude plugin list\` se é a ${VERSION}.`);
    return;
  }
  if (!plugin) throw new Error(`Plugin Claude não ficou instalado no âmbito do utilizador: ${id}.`);
  if (plugin.version !== VERSION) throw new Error(`Plugin Claude ficou na versão ${plugin.version}; esperada ${VERSION}.`);
  if (plugin.enabled === false) throw new Error(`Plugin Claude instalado mas desativado. Corre \`claude plugin enable ${id}\`.`);
  if (!plugin.installPath) {
    console.log(`POR CONFIRMAR: o Claude CLI não indicou onde está o plugin, e os ficheiros da ${VERSION} ficaram por comparar.`);
    return;
  }
  console.log(`CONFIGURADO: Claude Code — plugin ${id} ${VERSION}`);
}

/** Instala o plugin pessoal do Claude e configura ponteiros globais opcionais. */
function configure(args, doApply) {
  const agent = String(args.agent || 'claude').toLowerCase();
  if (!['claude', 'codex', 'gemini', 'all'].includes(agent)) throw new Error('Usa --agent claude, codex, gemini ou all.');

  const plans = [];
  if (agent === 'claude' || agent === 'all') {
    plans.push({ type: 'marketplace', name: 'Claude Code — marketplace/plugin Chuck', target: path.join(USER_HOME, '.chuck-ai', 'claude-marketplace') });
    const personalSkillsRoot = path.join(TOOLKIT_ROOT, '.chuck', 'adapters', 'claude', 'user-skills');
    for (const entry of fs.readdirSync(personalSkillsRoot, { withFileTypes: true })) {
      if (!entry.isDirectory()) continue;
      plans.push({
        type: 'personal-skill',
        name: `Claude Code — /${entry.name}`,
        source: path.join(personalSkillsRoot, entry.name),
        target: path.join(USER_HOME, '.claude', 'skills', entry.name)
      });
    }
  }
  const globalBlock = `${START}\n# Chuck\n\nQuando o repositório tiver \`.chuck/AGENTS.md\`, lê esse ficheiro como contrato canónico antes de tarefas de desenvolvimento. Segue o routing seletivo e não carregues toda a biblioteca por defeito.\n${END}`;
  if (agent === 'codex' || agent === 'all') plans.push({ type: 'block', name: 'Codex', target: path.join(USER_HOME, '.codex', 'AGENTS.md'), content: globalBlock });
  if (agent === 'gemini' || agent === 'all') plans.push({ type: 'block', name: 'Gemini CLI', target: path.join(USER_HOME, '.gemini', 'GEMINI.md'), content: globalBlock });

  for (const plan of plans.filter(item => item.type === 'block')) {
    if (fs.existsSync(plan.target) && fs.readFileSync(plan.target, 'utf8').includes('<!-- WELLS AI TOOLKIT START -->')) {
      throw new Error(`Bloco WELLS antigo em ${plan.target}: reconcilia a configuração pessoal antes de instalar Chuck.`);
    }
  }

  console.log(doApply ? '\nCONFIGURAÇÃO PESSOAL — plano a aplicar\n' : '\nSIMULAÇÃO DE CONFIGURAÇÃO PESSOAL — nada foi alterado\n');
  for (const plan of plans) console.log(`${plan.type === 'marketplace' ? 'PREPARAR/INSTALAR PLUGIN' : plan.type === 'personal-skill' ? 'INSTALAR SKILL' : 'ATUALIZAR REGRA'}: ${plan.name} -> ${plan.target}`);
  if (!doApply) {
    console.log('\nPara aplicar, repete com --apply.');
    return;
  }

  const id = stamp();
  for (const plan of plans) {
    if (plan.type === 'marketplace') {
      const marketplace = prepareClaudeMarketplace();
      const validate = runClaude(['plugin', 'validate', marketplace]);
      if (validate.available && validate.status !== 0) throw new Error(`Validação oficial do plugin Claude falhou: ${validate.stderr || validate.stdout}`);
      if (!validate.available) {
        console.log(`PREPARADO: ${marketplace}`);
        console.log('Claude CLI não encontrado. Depois de o instalar, repete `configure --agent claude --apply`.');
      } else {
        installClaudePlugin(marketplace);
      }
    } else if (plan.type === 'personal-skill') {
      if (fs.existsSync(plan.target) && fs.realpathSync(plan.target) === fs.realpathSync(plan.source)) {
        console.log(`JÁ CONFIGURADO: ${plan.name}`);
        continue;
      }
      // Uma ligação é do operador (setup_agents.py): fica como está e o destino não é tocado.
      if (fs.lstatSync(plan.target, { throwIfNoEntry: false })?.isSymbolicLink()) {
        // Lê só os ficheiros da origem: o destino não se percorre, e o que não se conseguir ler fica por confirmar.
        const same = pluginFiles(plan.source).every(name => {
          try { return fs.readFileSync(path.join(plan.source, name)).equals(fs.readFileSync(path.join(plan.target, name))); } catch { return false; }
        });
        console.log(same ? `JÁ CONFIGURADO: ${plan.name}`
          : `LIGAÇÃO MANTIDA: ${plan.name} aponta para ${fs.readlinkSync(plan.target)}; o conteúdo desta origem não foi confirmado lá.`);
        continue;
      }
      if (fs.existsSync(plan.target)) copyTree(plan.target, path.join(USER_HOME, '.chuck-ai', 'backups', id, 'claude', 'skills', path.basename(plan.target)), true);
      copyTree(plan.source, plan.target, true);
      console.log(`CONFIGURADO: ${plan.name}`);
    } else {
      upsertBlock(plan.target, plan.content);
      console.log(`CONFIGURADO: ${plan.name}`);
    }
  }
  console.log('Cursor: usa o prompt universal ou copia `.chuck/setup/CURSOR_USER_RULE.txt` para as User Rules.');
  console.log('Reinicia/recarrega os plugins do agente para aplicar a configuração.');
}

/** Memória e grafo (Python). Os argumentos seguem como vieram; só --project passa para a frente. */
function graphCommand(argv) {
  const rest = [...argv];
  const at = rest.indexOf('--project');
  const project = at >= 0 ? path.resolve(rest.splice(at, 2)[1] || '') : null;
  if (!project || !fs.existsSync(project)) throw new Error('Projeto inválido ou não indicado com --project.');
  // Fora do projeto: um ambiente virtual na árvore faz falhar o scanner de publicação.
  const venv = path.join(process.env.CHUCK_GRAPH_VENV || path.join(os.homedir(), '.chuck', 'graph-venv'), ...(process.platform === 'win32' ? ['Scripts', 'python.exe'] : ['bin', 'python']));
  // `setup` cria o ambiente com o Python do sistema; o resto prefere o ambiente próprio.
  const own = rest[0] !== 'setup' && fs.existsSync(venv) ? [venv] : [];
  const candidates = process.env.CHUCK_GRAPH_PYTHON ? [process.env.CHUCK_GRAPH_PYTHON] : [...own, ...(process.platform === 'win32' ? ['python', 'py'] : ['python3', 'python'])];
  const script = path.join(TOOLKIT_ROOT, '.chuck', 'tools', 'graph', 'cli.py');
  for (const python of candidates) {
    const child = spawnSync(python, ['-B', script, '--project', project, ...rest], { stdio: 'inherit' });
    if (child.error?.code === 'ENOENT') continue;
    if (child.error) throw child.error;
    process.exitCode = child.status ?? 1;
    return;
  }
  throw new Error('Python indisponível: memória e grafo não correm (modo degradado). Segue com collab.');
}

/** Entrada principal. */
function main() {
  const [command, ...rest] = process.argv.slice(2);
  const args = parseArgs(rest);

  if (command === 'graph') return graphCommand(rest);
  if (command === 'configure') return configure(args, Boolean(args.apply));
  if (command === 'refresh-template') {
    if (args.status) return distributionStatus(args);
    if (args.prepare) return prepareDistribution(Boolean(args.changed));
    if (typeof args.template !== 'string') throw new Error('Indica --template explicitamente.');
    return refreshTemplate(path.resolve(args.template), Boolean(args.apply), Boolean(args.distribution));
  }

  const project = args.project ? path.resolve(args.project) : null;
  if (!project || !fs.existsSync(project)) throw new Error('Projeto inválido ou não indicado com --project.');
  if (command === 'migrate') {
    const child = spawnSync(process.execPath, [path.join(TOOLKIT_ROOT, '.chuck/tools/chuck-layout.mjs'), 'migrate', project,
      ...(args.apply ? ['--apply'] : [])], {stdio: 'inherit'});
    if (child.error) throw child.error;
    process.exitCode = child.status ?? 1;
    return;
  }
  const runtimeDirectory = path.dirname(RUNTIME_MANIFEST.entrypoint);
  for (const otherDirectory of ['.agents', '.wells']) {
    if (fs.existsSync(path.join(project, otherDirectory))) {
      throw new Error(`O projeto usa ${otherDirectory}. Migra-o antes de executar o runtime.`);
    }
  }
  const template = findTemplate(args.template);

  if (command === 'apply') return applyCommand(project, 'apply', template, Boolean(args.apply));
  if (command === 'sync') return applyCommand(project, 'sync', template, Boolean(args.apply));
  if (command === 'audit') return audit(project);
  if (command === 'knowledge') return knowledgeCommand(project, args, Boolean(args.apply));
  if (command === 'integrations') return integrationsCommand(project, args, Boolean(args.apply));
  if (command === 'github') return githubCommand(project, args, Boolean(args.apply));
  if (command === 'review') return reviewCommand(project, args);
  if (command === 'collab') return args._[0] === 'checkpoint' ? checkpointCommand(project, args, runtimeDirectory) : collabCommand(project, args, runtimeDirectory);
  if (command === 'cloud') return cloudCommand(project, args, runtimeDirectory);
  if (command === 'efficiency') return efficiencyCommand(project, args);
  if (command === 'simplify') return simplifyCommand(project, args);
  if (command === 'context') return contextCommand(project, args);
  if (command === 'rea') return reaCommand(project, args);
  if (command === 'add') return addExtension(project, args, Boolean(args.apply));
  if (command === 'enable') return setExtensionState(project, args, true, Boolean(args.apply));
  if (command === 'disable') return setExtensionState(project, args, false, Boolean(args.apply));
  throw new Error('Usa configure, apply, sync, migrate, audit, knowledge, integrations, github, review, collab, cloud, graph, efficiency, simplify, context, rea, add, enable, disable ou refresh-template.');
}

try {
  main();
} catch (error) {
  console.error(`ERRO: ${redactSecrets(error.message)}`);
  process.exitCode = 1;
}
