/**
 * Checkpoint de desenvolvimento entre o PC e a Cloud: um JSON sanitizado que viaja na branch.
 * É só dados. Não leva SQLite, comandos, caminhos de máquina nem a memória toda, e não prova autoria.
 */
import crypto from 'node:crypto';
import fs from 'node:fs';
import path from 'node:path';
import { spawnSync } from 'node:child_process';
import { load, loadConfig, memory, packetFile, save, treeDigest } from './collab.mjs';
import { checkObjective, redactDeep, redactSecrets } from './inputs.mjs';

const SCHEMA = 'chuck-checkpoint/1';
const ID = /^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/;
const STATES = ['planning', 'implementing', 'verifying', 'reworking', 'done', 'escalated'];
const KEYS = ['schema', 'createdAt', 'origin', 'runtime', 'repo', 'branch', 'head', 'codeTree', 'id', 'objective', 'next',
  'criteria', 'done', 'tests', 'skills', 'mcps', 'packet', 'learnings', 'digest'];
// Os comandos das suites ficam de fora: o coordenador executa-os, e um ficheiro da branch não os pode ditar.
const PACKET_KEYS = ['uid', 'profile', 'objective', 'contract', 'risk', 'domain', 'environment', 'route', 'base', 'state',
  'plan', 'planner', 'criteria', 'implemented', 'tests', 'rounds', 'suites', 'externalCalls', 'corrections', 'createdAt'];
const LEARNING_KEYS = ['domain', 'scope', 'status', 'outcome', 'environment', 'situation', 'action', 'result', 'cause', 'fix',
  'prevention', 'limitations'];

function fail(message) { throw new Error(message); }
const sha = value => crypto.createHash('sha256').update(value).digest('hex');
const pick = (value, keys) => Object.fromEntries(keys.filter(key => value[key] !== undefined).map(key => [key, value[key]]));
const list = value => String(typeof value === 'string' ? value : '').split(';').map(item => item.trim()).filter(Boolean);

function git(project, ...args) {
  const result = spawnSync('git', args, { cwd: project, encoding: 'utf8', timeout: 20000, maxBuffer: 64 * 1024 * 1024 });
  if (result.error || result.status !== 0) fail('Git indisponível: o checkpoint precisa de um repositório Git.');
  return result.stdout.trim();
}

/** O mesmo repositório em qualquer clone: dono e nome, sem servidor, protocolo nem credenciais. */
export function repoSlug(url) {
  return String(url).trim().replace(/\\/g, '/').replace(/\.git\/?$/, '').replace(/\/$/, '')
    .split(/[/:]/).filter(Boolean).slice(-2).join('/').toLowerCase();
}
function repo(project) {
  const remote = spawnSync('git', ['config', '--get', 'remote.origin.url'], { cwd: project, encoding: 'utf8' });
  return repoSlug(remote.status === 0 && remote.stdout.trim() ? remote.stdout : path.basename(path.resolve(project)));
}

/** O código versionado, sem o estado do runtime: o commit do próprio checkpoint não o altera. */
export function codeTree(project, runtimeDir) {
  return sha(git(project, 'ls-tree', '-r', 'HEAD').split('\n').filter(line => !line.split('\t')[1]?.startsWith(`${runtimeDir}/state/`)).join('\n'));
}

const canonical = value => {
  if (Array.isArray(value)) return value.map(canonical);
  if (value && typeof value === 'object') return Object.fromEntries(Object.keys(value).sort().map(key => [key, canonical(value[key])]));
  return value;
};
export const digestOf = document => sha(JSON.stringify(canonical(pick(document, KEYS.filter(key => key !== 'digest')))));

// Esquema do que se importa: só estes campos, com estes tipos, em todos os níveis.
const object = value => value !== null && typeof value === 'object' && !Array.isArray(value);
const text = value => typeof value === 'string';
const bool = value => typeof value === 'boolean';
const count = value => Number.isInteger(value) && value >= 0;
const optional = check => value => value === undefined || value === null || check(value);
const oneOf = (...values) => value => values.includes(value);
const listOf = check => value => Array.isArray(value) && value.length <= 200 && value.every(check);
const shape = fields => value => object(value) && Object.keys(value).every(key => Object.hasOwn(fields, key)) &&
  Object.entries(fields).every(([key, check]) => check(value[key]));
const relativeFile = value => text(value) && !path.isAbsolute(value) && !value.includes('..');
const label = value => text(value) && /^[A-Za-z-]{1,24}$/.test(value);

const MCP = shape({ name: text, call: text, evidence: text });
const FINDING = shape({ fp: text, severity: oneOf('critical', 'high', 'medium', 'low'), material: bool, file: relativeFile,
  line: optional(Number.isInteger), message: text, recommendation: text, blocking: bool });
const PACKET = shape({
  uid: optional(text), profile: text, objective: text, contract: optional(text), risk: optional(text), domain: optional(text),
  environment: optional(text), route: optional(shape({ intent: optional(label), complexity: optional(label), risk: optional(label), environment: optional(label) })), base: text,
  state: oneOf(...STATES), plan: optional(text), planner: optional(text), criteria: listOf(text),
  implemented: listOf(shape({ agent: text, digest: text, note: optional(text), skills: optional(listOf(text)), mcps: optional(listOf(MCP)), at: text })),
  tests: listOf(shape({ suite: text, result: oneOf('pass', 'fail'), digest: optional(text), environment: optional(text), source: optional(text),
    at: optional(text), head: optional(text), output: optional(text), imported: optional(bool) })),
  rounds: listOf(shape({ n: count, verifier: text, digest: text, head: optional(text), applied: optional(listOf(text)), summary: optional(text),
    findings: listOf(FINDING), at: optional(text) })),
  suites: optional(listOf(value => text(value) && ID.test(value))), externalCalls: count, corrections: optional(count), createdAt: optional(text)
});
// Só genéricas e completas: o que a memória recusaria falha aqui, antes de qualquer efeito.
const LEARNING = value => object(value) && Object.entries(value).every(([key, item]) => LEARNING_KEYS.includes(key) && text(item)) &&
  ['domain', 'situation', 'action'].every(key => value[key]?.trim()) && value.scope === 'generic' && ['success', 'failure'].includes(value.outcome);
const DOCUMENT = {
  schema: text, createdAt: text, origin: oneOf('cloud', 'local'), runtime: text, repo: text, branch: text, head: text, codeTree: text,
  id: value => text(value) && ID.test(value), objective: text, next: text, criteria: listOf(text), done: listOf(text),
  tests: listOf(shape({ suite: text, result: oneOf('pass', 'fail', 'blocked'), environment: optional(text), at: optional(text), head: optional(text) })),
  skills: listOf(text), mcps: listOf(MCP), packet: value => value === null || PACKET(value), learnings: listOf(LEARNING), digest: text
};

function exportCheckpoint(project, args, runtimeDir, config) {
  const id = args.id;
  if (!ID.test(id || '')) fail('Indica --id com letras, números, ponto, hífen ou sublinhado (até 64).');
  if (typeof args.next !== 'string' || !args.next.trim()) fail('Indica --next: o próximo passo real.');
  const exclude = `:(exclude)${runtimeDir}/state`;
  if (git(project, 'status', '--porcelain', '--', '.', exclude)) fail('Há alterações por gravar: faz commit antes, senão o checkpoint descreve código que não viaja.');
  const packet = fs.existsSync(packetFile(project, runtimeDir, id)) ? load(project, runtimeDir, id) : null;
  const objective = checkObjective(packet?.objective || args.objective);
  const tests = packet ? packet.tests.map(test => pick(test, ['suite', 'result', 'environment', 'at', 'head']))
    : [].concat(args.test ?? []).map(entry => {
      const [suite, result] = String(entry).split('=');
      if (!suite || !['pass', 'fail', 'blocked'].includes(result)) fail('Usa --test suite=pass|fail|blocked.');
      return { suite, result };
    });
  const used = key => (packet?.implemented || []).flatMap(item => item[key] || []);
  let learnings = [];
  if (args.learnings) {
    const since = packet?.createdAt || (typeof args.since === 'string' ? args.since : new Date(Date.now() - 86400000).toISOString());
    // Só as genéricas: o que é do projeto regista-se em `state/`, que já viaja no Git.
    learnings = memory(project, runtimeDir, ['export', '--since', since])?.learnings;
    if (!learnings) fail('A memória não respondeu; exporta sem --learnings ou corre `graph doctor`.');
  }
  const document = redactDeep({
    schema: SCHEMA, createdAt: new Date().toISOString(), origin: process.env.CLAUDE_CODE_REMOTE === 'true' ? 'cloud' : 'local',
    runtime: JSON.parse(fs.readFileSync(path.join(project, runtimeDir, 'manifest.json'), 'utf8')).version,
    repo: repo(project), branch: git(project, 'branch', '--show-current'), head: git(project, 'rev-parse', 'HEAD'),
    codeTree: codeTree(project, runtimeDir), id, objective, next: args.next.trim(),
    criteria: packet?.criteria || list(args.criteria), done: list(args.done), tests,
    skills: [...new Set([...used('skills'), ...String(typeof args.skills === 'string' ? args.skills : '').split(',').map(item => item.trim()).filter(Boolean)])],
    mcps: used('mcps'), learnings,
    // Das suites seguem os nomes: os comandos não viajam, para um ficheiro da branch não os ditar.
    packet: packet ? { ...pick(packet, PACKET_KEYS), suites: (packet.suites || []).map(suite => suite.name) } : null
  });
  document.digest = digestOf(document);
  const text = `${JSON.stringify(document, null, 2)}\n`;
  if (Buffer.byteLength(text) > config.limits.maxPacketBytes) fail(`O checkpoint excede ${config.limits.maxPacketBytes} bytes; resume findings e aprendizagens.`);
  const directory = path.join(project, runtimeDir, 'state', 'checkpoints');
  const file = path.join(directory, `${id}.json`);
  if ([directory, file].some(target => fs.lstatSync(target, { throwIfNoEntry: false })?.isSymbolicLink())) fail('Destino ligado externamente; exportação recusada.');
  fs.mkdirSync(directory, { recursive: true });
  fs.writeFileSync(file, text);
  return { file: path.relative(project, file).replaceAll('\\', '/'), digest: document.digest, codeTree: document.codeTree,
    learnings: learnings.length, next: 'Revê o ficheiro, faz commit na branch de trabalho e publica-a com autorização.' };
}

function read(project, file, config) {
  if (typeof file !== 'string') fail('Indica --file.');
  const source = path.resolve(project, file);
  const stat = fs.lstatSync(source, { throwIfNoEntry: false });
  if (!stat?.isFile()) fail('O checkpoint tem de ser um ficheiro regular.');
  if (stat.size > config.limits.maxPacketBytes) fail('Checkpoint demasiado grande.');
  const document = JSON.parse(fs.readFileSync(source, 'utf8'));
  if (!object(document) || document.schema !== SCHEMA) fail(`Esquema desconhecido; esperado ${SCHEMA}.`);
  const unknown = Object.keys(document).filter(key => !KEYS.includes(key));
  if (unknown.length) fail(`Campos inesperados: ${unknown.join(', ')}.`);
  if (document.packet !== null && object(document.packet)) {
    const extra = Object.keys(document.packet).filter(key => !PACKET_KEYS.includes(key));
    if (extra.length) fail(`Campos inesperados no pacote: ${extra.join(', ')}.`);
  }
  const invalid = Object.entries(DOCUMENT).filter(([key, check]) => !check(document[key])).map(([key]) => key);
  if (invalid.length) fail(`Campos em falta ou inválidos: ${invalid.join(', ')}.`);
  if (document.digest !== digestOf(document)) fail('O conteúdo não corresponde ao digest do checkpoint.');
  if (JSON.stringify(redactDeep(document)) !== JSON.stringify(document)) fail('O checkpoint contém o que parece um segredo; não é importado.');
  const { packet } = document;
  if (packet !== null) {
    if (!config.profiles[packet.profile]?.packet) fail('Perfil desconhecido neste runtime.');
    if (!/^[0-9a-f]{40,64}$/.test(packet.base)) fail('Base do pacote inválida.');
    checkObjective(packet.objective);
  }
  return document;
}

/** O código local é o do checkpoint: o mesmo commit de código e nada por gravar. */
function sameCode(project, document, runtimeDir) {
  return document.codeTree === codeTree(project, runtimeDir) &&
    !git(project, 'status', '--porcelain', '--', '.', `:(exclude)${runtimeDir}/state`);
}

function importCheckpoint(project, args, runtimeDir, config) {
  const document = read(project, args.file, config);
  if (document.repo !== repo(project)) fail(`O checkpoint é do repositório ${document.repo}.`);
  // Antes de qualquer efeito: sobre outro código, o que o checkpoint diz não se aplica.
  if (!sameCode(project, document, runtimeDir)) {
    fail(`O código deste checkout não é o do checkpoint (${document.branch} ${document.head.slice(0, 12)}) ou há alterações por gravar. ` +
      'Nada foi importado: muda para essa revisão, ou lê o ficheiro e retoma à mão.');
  }
  // Sem a evidência da origem nada chega como verificado; sem ambiente conhecido, não vale como falha deste.
  const entries = args.learnings ? document.learnings.map(item => ({ ...pick(item, LEARNING_KEYS),
    environment: item.environment || 'desconhecido', status: item.status === 'contradicted' ? 'contradicted' : 'observation' })) : [];
  if (entries.length && memory(project, runtimeDir, ['record', '--check', '--file', '-'], JSON.stringify(entries))?.checked !== entries.length) {
    fail('A memória recusa pelo menos uma aprendizagem deste checkpoint, ou não respondeu. Nada foi importado: importa sem --learnings ou corre `graph doctor`.');
  }
  let state = null;
  if (document.packet) {
    const { packet } = document;
    if (fs.existsSync(packetFile(project, runtimeDir, document.id))) {
      const local = load(project, runtimeDir, document.id);
      if (local.checkpoint !== document.digest) fail(`Já existe o pacote ${document.id} com outro conteúdo; não sobrescrevo. Compara-os ou importa noutro checkout.`);
      state = local.state;
    } else {
      const suites = (packet.suites || []).map(name => ({ name, command: null, argv: null }));
      // Os testes eram do outro ambiente: um pacote concluído volta a pedir prova local.
      state = packet.state === 'done' && suites.length ? 'verifying' : packet.state;
      save(project, runtimeDir, config, {
        ...packet, version: 2, id: document.id, state, suites, roles: { ...config.roles },
        limits: { maxRounds: config.limits.maxRounds, maxExternalCalls: config.limits.maxExternalCalls },
        // Testes e rondas ficam como histórico, sem digest: não satisfazem nenhum portão neste checkout.
        tests: packet.tests.map(test => ({ ...test, digest: '', imported: true })),
        rounds: packet.rounds.map(round => ({ ...round, digest: '' })),
        digest: treeDigest(project, runtimeDir), checkpoint: document.digest
      });
    }
  }
  let learned = 0;
  for (const entry of entries) {
    if (memory(project, runtimeDir, ['record', '--file', '-'], JSON.stringify(entry))?.id) learned += 1;
  }
  return {
    id: document.id, state, origin: document.origin, branch: document.branch, head: document.head,
    objective: document.objective, next: redactSecrets(document.next), done: document.done, criteria: document.criteria,
    historicalTests: document.tests, requiredSuites: document.packet?.suites || [], learned, learningsFailed: entries.length - learned, learningsInFile: document.learnings.length,
    note: 'Código igual ao do checkpoint. Volta a correr os testes neste ambiente.'
  };
}

export function checkpointCommand(project, args, runtimeDir) {
  const action = args._?.[1];
  const config = loadConfig(project, runtimeDir);
  if (action === 'export') return console.log(JSON.stringify(exportCheckpoint(project, args, runtimeDir, config), null, 2));
  if (action === 'import') return console.log(JSON.stringify(importCheckpoint(project, args, runtimeDir, config), null, 2));
  fail('Usa collab checkpoint export|import.');
}
