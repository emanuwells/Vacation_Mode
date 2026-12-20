/** Colaboração entre agentes: perfis direct, collaborative e critical. Sem dependências nem rede por defeito. */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { resolveCodexInvocation, codexEnvironment, assertSafeAgentChanges } from './review.mjs';

const ID = /^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/;
const SEVERITIES = ['critical', 'high', 'medium', 'low'];
const STEPS = ['plan', 'implement', 'test', 'verify'];
const AGENTS = ['codex', 'claude'];
const VERIFY_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['summary', 'findings'],
  properties: {
    summary: { type: 'string' },
    findings: { type: 'array', items: {
      type: 'object', additionalProperties: false, required: ['severity', 'file', 'line', 'message', 'recommendation'],
      properties: { severity: { type: 'string', enum: SEVERITIES }, file: { type: 'string' }, line: { type: ['integer', 'null'] },
        message: { type: 'string' }, recommendation: { type: 'string' } } } }
  }
};
const IMPLEMENT_SCHEMA = { type: 'object', additionalProperties: false, required: ['note'], properties: { note: { type: 'string' } } };
const PLAN_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['plan', 'criteria'],
  properties: { plan: { type: 'string' }, criteria: { type: 'array', items: { type: 'string' } } }
};

function fail(message) { throw new Error(message); }
const sha = value => crypto.createHash('sha256').update(value).digest('hex');
const words = text => String(text).trim().split(/\s+/).filter(Boolean);

function git(project, args, input) {
  const result = spawnSync('git', args, { cwd: project, encoding: 'buffer', maxBuffer: 64 * 1024 * 1024, timeout: 20000, input });
  if (result.error || result.status !== 0) fail('Git indisponível: a colaboração precisa de um repositório Git.');
  return result.stdout;
}

/** Carrega os perfis e aplica o ficheiro de projeto (só perfil, papéis e rondas até ao teto). */
export function loadConfig(project, runtimeDir) {
  const base = JSON.parse(fs.readFileSync(path.join(project, runtimeDir, 'core', 'collaboration.json'), 'utf8'));
  const local = path.join(project, runtimeDir, 'state', 'collab', 'config.json');
  if (!fs.existsSync(local)) return base;
  let extra;
  try { extra = JSON.parse(fs.readFileSync(local, 'utf8')); } catch { fail('state/collab/config.json inválido.'); }
  const config = structuredClone(base);
  if (extra.default !== undefined) {
    if (!config.profiles[extra.default]) fail(`Perfil desconhecido em config.json: ${extra.default}`);
    config.default = extra.default;
  }
  for (const role of Object.keys(config.roles)) {
    if (extra.roles?.[role] !== undefined) {
      if (!AGENTS.includes(extra.roles[role])) fail(`Agente inválido para ${role}: ${extra.roles[role]}`);
      config.roles[role] = extra.roles[role];
    }
  }
  if (extra.maxRounds !== undefined) {
    const rounds = Number(extra.maxRounds);
    if (!Number.isInteger(rounds) || rounds < 1 || rounds > base.limits.maxRoundsCeiling) fail(`maxRounds deve estar entre 1 e ${base.limits.maxRoundsCeiling}.`);
    config.limits.maxRounds = rounds;
  }
  return config;
}

/** Digest do conteúdo do trabalho (HEAD, diff e ficheiros novos), sem o estado do próprio runtime. */
export function treeDigest(project, runtimeDir) {
  const exclude = [`:(exclude)${runtimeDir}/state`];
  const hash = crypto.createHash('sha256');
  hash.update(git(project, ['rev-parse', 'HEAD']));
  hash.update(git(project, ['diff', 'HEAD', '--binary', '--no-ext-diff', '--', '.', ...exclude]));
  const untracked = git(project, ['ls-files', '--others', '--exclude-standard', '-z', '--', '.', ...exclude]).toString('utf8').split('\0').filter(Boolean).sort();
  for (const name of untracked) {
    const file = path.join(project, name);
    const stat = fs.lstatSync(file);
    hash.update(`\0${name}\0`);
    if (stat.isFile()) hash.update(fs.readFileSync(file));
  }
  return hash.digest('hex');
}

export function fingerprint(finding) {
  const message = String(finding.message).toLowerCase().replace(/\d+/g, '#').replace(/\s+/g, ' ').trim().slice(0, 80);
  return sha(`${String(finding.file).replaceAll('\\', '/')}|${message}`).slice(0, 16);
}

const packetFile = (project, runtimeDir, id) => {
  if (!ID.test(id || '')) fail('Indica --id com letras, números, ponto, hífen ou sublinhado (até 64).');
  return path.join(project, runtimeDir, 'state', 'collab', `${id}.json`);
};

function load(project, runtimeDir, id) {
  const file = packetFile(project, runtimeDir, id);
  if (!fs.existsSync(file)) fail(`Pacote ${id} inexistente. Usa collab start.`);
  return JSON.parse(fs.readFileSync(file, 'utf8'));
}

function save(project, runtimeDir, config, packet) {
  packet.updatedAt = new Date().toISOString();
  const text = `${JSON.stringify(packet, null, 2)}\n`;
  if (Buffer.byteLength(text) > config.limits.maxPacketBytes) fail(`O pacote excede ${config.limits.maxPacketBytes} bytes. Resume o plano e os findings.`);
  const file = packetFile(project, runtimeDir, packet.id);
  fs.mkdirSync(path.dirname(file), { recursive: true });
  const ignore = path.join(path.dirname(file), '.gitignore');
  if (!fs.existsSync(ignore)) fs.writeFileSync(ignore, '*\n!.gitignore\n', { mode: 0o600 });
  const temporary = `${file}.${process.pid}.tmp`;
  try { fs.writeFileSync(temporary, text, { mode: 0o600 }); fs.renameSync(temporary, file); }
  finally { if (fs.existsSync(temporary)) fs.unlinkSync(temporary); }
}

const profileOf = (config, packet) => config.profiles[packet.profile];
const blocking = (config, packet, findings) => findings.filter(f => profileOf(config, packet).blockingSeverities.includes(f.severity));
const environment = () => `${process.platform}/${process.arch}/${process.version}/${process.env.CHUCK_TEST_ENVIRONMENT || 'default'}`;
const testPassed = (packet, suite, digest) => packet.tests.some(t => t.suite === suite && t.digest === digest && t.environment === environment() && t.result === 'pass');
const currentRound = packet => packet.rounds[packet.rounds.length - 1];

function missingSuites(config, packet, digest) {
  return (profileOf(config, packet).requiredSuites || []).filter(suite => !testPassed(packet, suite, digest));
}

function clean(findings, limit) {
  if (!Array.isArray(findings)) fail('findings deve ser uma lista.');
  return findings.slice(0, limit).map(f => {
    if (!f || !SEVERITIES.includes(f.severity) || typeof f.file !== 'string' || typeof f.message !== 'string' || path.isAbsolute(f.file) || f.file.includes('..')) fail('Finding inválido.');
    return { fp: fingerprint(f), severity: f.severity, file: f.file.replaceAll('\\', '/'), line: Number.isInteger(f.line) ? f.line : null,
      message: f.message.slice(0, 400), recommendation: String(f.recommendation || '').slice(0, 400) };
  });
}

/** Instrução curta para o próximo agente: cita o pacote em vez de repetir o contexto. */
export function promptFor(config, packet, project, runtimeDir) {
  const file = `${runtimeDir}/state/collab/${packet.id}.json`;
  const goal = words(packet.objective).slice(0, 40).join(' ');
  const rules = 'Não reexplores o repositório; confia no pacote. Não faças commit, push nem aplicação em produção.';
  let text;
  if (packet.state === 'planning') text = `Lê ${file}. Papel: planeador. Objetivo: ${goal}. Devolve um plano curto e critérios de aceitação verificáveis. Não edites ficheiros. ${rules}`;
  else if (packet.state === 'implementing') text = `Lê ${file}. Papel: implementador. Objetivo: ${goal}. Segue o plano, executa os testes relevantes e regista o resultado com collab record. ${rules}`;
  else if (packet.state === 'reworking' && packet.testFailure) {
    const tail = words(packet.testFailure.output).slice(-40).join(' ');
    text = `Lê ${file}. Papel: implementador. Corrige a causa da falha do teste ${packet.testFailure.suite}; não alteres o teste para o fazer passar. Fim da saída: ${tail}. ${rules}`;
  } else if (packet.state === 'reworking') {
    const open = currentRound(packet)?.findings.filter(f => f.blocking).slice(0, 5).map(f => `${f.file}: ${f.message.slice(0, 80)}`).join('; ');
    text = `Lê ${file}. Papel: implementador, ronda ${packet.rounds.length}. Corrige só estes findings bloqueantes: ${open}. Repete só os testes afetados. ${rules}`;
  } else if (packet.state === 'verifying') text = `Lê ${file}. Papel: verificador independente, modo só de leitura. Consulta o diff Git face à base e revê os ficheiros afetados segundo critérios e testes já registados; não os repitas se o digest coincidir. Devolve findings com ficheiro, linha e recomendação, ou lista vazia. ${rules}`;
  else text = `Pacote ${packet.id} em ${packet.state}. Sem passo seguinte automático.`;
  if (words(text).length > config.limits.promptWords) fail('Prompt acima do limite de palavras.');
  return text;
}

function roleFor(config, packet) {
  const map = { planning: 'planner', implementing: 'implementer', reworking: 'implementer', verifying: 'verifier' };
  const role = map[packet.state];
  return role ? { role, agent: packet.roles[role] } : null;
}

// ---- adaptadores -----------------------------------------------------------------------------
function candidates(name) {
  if (process.env[`CHUCK_${name.toUpperCase()}_BIN`]) return [process.env[`CHUCK_${name.toUpperCase()}_BIN`]];
  return [name];
}

function probe(name, args) {
  for (const command of candidates(name)) {
    try {
      const invocation = name === 'codex' || /\.(?:mjs|js|cjs)$/i.test(command) ? resolveCodexInvocation(command) : { binary: command, prefix: [] };
      const result = spawnSync(invocation.binary, [...invocation.prefix, ...args], { encoding: 'utf8', timeout: 15000 });
      if (!result.error && result.status === 0) return { invocation, output: `${result.stdout}\n${result.stderr}` };
    } catch { /* tenta o seguinte */ }
  }
  return null;
}

export function doctor() {
  const need = { codex: ['--sandbox', '--output-schema', '--ephemeral'], claude: ['--print', '--settings', '--json-schema', '--tools', '--permission-mode'] };
  const report = { adapters: {}, manual: { available: true, note: 'Passa o pacote entre sessões com collab next e collab record.' },
    notProven: ['autenticação dos agentes', 'execução ponta a ponta', 'quota disponível'], modelCalls: false };
  for (const name of AGENTS) {
    const version = probe(name, ['--version']);
    if (!version) { report.adapters[name] = { installed: false, hint: `Define CHUCK_${name.toUpperCase()}_BIN com o executável ou põe-o no PATH.` }; continue; }
    const help = probe(name, name === 'codex' ? ['exec', '--help'] : ['--help']);
    const text = help?.output || '';
    const flags = Object.fromEntries(need[name].map(flag => [flag, text.includes(flag)]));
    report.adapters[name] = { installed: true, version: version.output.trim().split(/\r?\n/)[0], flags, automatic: Object.values(flags).every(Boolean) };
  }
  return report;
}

function claudeEnvironment() {
  const keep = ['PATH', 'Path', 'PATHEXT', 'HOME', 'USERPROFILE', 'APPDATA', 'LOCALAPPDATA', 'TMPDIR', 'TMP', 'TEMP', 'SYSTEMROOT', 'SystemRoot', 'COMSPEC', 'LANG', 'LC_ALL', 'TERM', 'HTTP_PROXY', 'HTTPS_PROXY', 'NO_PROXY', 'ANTHROPIC_API_KEY', 'CLAUDE_CONFIG_DIR'];
  const env = { CI: '1' };
  for (const key of keep) if (process.env[key] !== undefined) env[key] = process.env[key];
  return env;
}

function failureReason(result) {
  const diagnostic = String(result.stderr || '') + String(result.stdout || '');
  if (result.error?.code === 'ETIMEDOUT') return 'timeout';
  if (/quota|rate limit|usage limit|insufficient credits|429/i.test(diagnostic)) return 'quota/limite';
  if (/unauthorized|authentication|login required|401/i.test(diagnostic)) return 'autenticação';
  if (/sandbox|access.denied|permission denied/i.test(diagnostic)) return 'sandbox/permissão';
  if (/network|connect|socket|dns|timed out/i.test(diagnostic)) return 'conectividade';
  if (/schema|invalid argument|unexpected argument/i.test(diagnostic)) return 'interface/esquema';
  return result.error?.code || `exit ${result.status}`;
}

function runAgent(agent, project, runtimeDir, prompt, schema, timeout, writable) {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-collab-'));
  try {
    if (agent === 'codex') {
      const schemaFile = path.join(tmp, 'schema.json');
      const answer = path.join(tmp, 'answer.json');
      fs.writeFileSync(schemaFile, JSON.stringify(schema));
      const found = probe('codex', ['--version']);
      if (!found) fail('Codex CLI ausente (CHUCK_CODEX_BIN).');
      const result = spawnSync(found.invocation.binary, [...found.invocation.prefix, 'exec', '--ephemeral', '--sandbox', writable ? 'workspace-write' : 'read-only', '--output-schema', schemaFile, '--output-last-message', answer, '-'],
        { cwd: project, input: prompt, encoding: 'utf8', timeout, maxBuffer: 4 * 1024 * 1024, env: codexEnvironment() });
      if (result.error || result.status !== 0) fail(`Codex não concluiu (${failureReason(result)}); o passo fica pendente.`);
      return JSON.parse(fs.readFileSync(answer, 'utf8'));
    }
    const settings = path.join(project, runtimeDir, 'adapters', 'claude', 'settings.json');
    if (!fs.existsSync(settings)) fail('Falta o adaptador Claude (settings.json); sem proteções não há chamada.');
    const found = probe('claude', ['--version']);
    if (!found) fail('Claude Code ausente (CHUCK_CLAUDE_BIN).');
    const tools = writable ? 'Read,Grep,Glob,Edit,Write' : 'Read,Grep,Glob';
    const result = spawnSync(found.invocation.binary, [...found.invocation.prefix, '--print', '--settings', settings, '--output-format', 'json', '--json-schema', JSON.stringify(schema), '--tools', tools, '--allowedTools', tools, '--permission-mode', writable ? 'acceptEdits' : 'default', '--no-session-persistence'],
      { cwd: project, input: prompt, encoding: 'utf8', timeout, maxBuffer: 4 * 1024 * 1024, env: claudeEnvironment() });
    if (result.error || result.status !== 0) fail(`Claude Code não concluiu (${failureReason(result)}); o passo fica pendente.`);
    const data = JSON.parse(result.stdout);
    if (data.is_error || !data.structured_output) fail('Claude Code devolveu um erro.');
    return data.structured_output;
  } finally { fs.rmSync(tmp, { recursive: true, force: true }); }
}

// ---- comandos --------------------------------------------------------------------------------
function start(project, runtimeDir, config, args) {
  const profile = args.profile || config.default;
  if (!config.profiles[profile]) fail(`Perfil desconhecido: ${profile}. Usa ${Object.keys(config.profiles).join(', ')}.`);
  if (profile === 'critical' && !args.collaborate) return { profile, packet: false, next: 'Executa localmente os controlos críticos existentes; colaboração apenas com --collaborate.' };
  if (!config.profiles[profile].packet) return { profile, packet: false, next: 'implementa e testa; sem pacote nem chamadas externas.' };
  const file = packetFile(project, runtimeDir, args.id);
  if (fs.existsSync(file)) fail(`O pacote ${args.id} já existe; usa collab status.`);
  if (typeof args.objective !== 'string' || !args.objective.trim()) fail('Indica --objective.');
  for (const field of config.profiles[profile].requiredFields || []) {
    if (typeof args[field] !== 'string' || !args[field].trim()) fail(`O perfil ${profile} exige --${field}.`);
  }
  if (args.risk && !['low', 'medium', 'high'].includes(args.risk)) fail('--risk: low, medium ou high.');
  const packet = {
    version: 1, id: args.id, profile, objective: args.objective.trim().slice(0, 600), contract: args.contract || null, risk: args.risk || null,
    base: git(project, ['rev-parse', 'HEAD']).toString().trim(), digest: treeDigest(project, runtimeDir), state: 'planning',
    roles: { ...config.roles }, plan: null, criteria: [], implemented: [], tests: [], rounds: [], externalCalls: 0,
    limits: { maxRounds: config.limits.maxRounds, maxExternalCalls: config.limits.maxExternalCalls },
    suites: parseSuites(args.test), corrections: 0,
    createdAt: new Date().toISOString()
  };
  if (!profileOf(config, packet).steps.includes('plan')) packet.state = 'implementing';
  save(project, runtimeDir, config, packet);
  return summary(config, packet, project, runtimeDir);
}

function summary(config, packet, project, runtimeDir) {
  const digest = treeDigest(project, runtimeDir);
  const next = roleFor(config, packet);
  return { id: packet.id, profile: packet.profile, state: packet.state, round: packet.rounds.length, maxRounds: packet.limits.maxRounds,
    externalCalls: `${packet.externalCalls}/${packet.limits.maxExternalCalls}`, digestChanged: digest !== packet.digest,
    testsCurrent: packet.tests.filter(test => test.digest === digest && test.environment === environment()).map(({suite, result}) => ({suite, result})),
    next: next ? { ...next, prompt: promptFor(config, packet, project, runtimeDir) } : null, reason: packet.reason || null };
}

function recordStep(project, runtimeDir, config, packet, args, step) {
  const digest = treeDigest(project, runtimeDir);
  const external = args.external === true;
  if (external && packet.externalCalls >= packet.limits.maxExternalCalls) fail('Limite de chamadas externas atingido.');
  const agent = args.agent;
  if (agent !== undefined && !AGENTS.includes(agent)) fail(`--agent: ${AGENTS.join(' ou ')}.`);
  if (step === 'plan') {
    if (packet.state !== 'planning') fail(`O pacote está em ${packet.state}; o plano já foi registado.`);
    if (typeof args.plan !== 'string' || !args.plan.trim()) fail('Indica --plan.');
    packet.plan = args.plan.trim().slice(0, 4000);
    packet.criteria = String(args.criteria || '').split(';').map(x => x.trim()).filter(Boolean).slice(0, 20);
    packet.state = 'implementing';
    if (external) packet.externalCalls += 1;
  } else if (step === 'implement') {
    if (!['implementing', 'reworking'].includes(packet.state)) fail(`O pacote está em ${packet.state}; não aguarda implementação.`);
    const last = packet.implemented[packet.implemented.length - 1];
    if (packet.state === 'reworking' && digest === packet.digest) fail('A árvore não mudou desde a verificação: não há retrabalho a verificar.');
    if (last && last.digest === digest) fail('A árvore não mudou desde a última implementação registada.');
    packet.implemented.push({ agent: agent || packet.roles.implementer, digest, note: String(args.note || '').slice(0, 400), at: new Date().toISOString() });
    packet.digest = digest;
    packet.state = 'verifying';
    delete packet.testFailure;
    if (external) packet.externalCalls += 1;
  } else if (step === 'test') {
    if (typeof args.suite !== 'string' || !['pass', 'fail'].includes(args.result)) fail('Indica --suite e --result pass|fail.');
    packet.tests = packet.tests.filter(t => !(t.suite === args.suite && t.digest === digest && t.environment === environment()));
    packet.tests.push({ suite: args.suite, digest, environment: environment(), result: args.result, at: new Date().toISOString() });
  } else {
    recordVerify(project, runtimeDir, config, packet, args, digest, agent, external);
  }
  if (step !== 'test') packet.history = [...(packet.history || []), { step, at: new Date().toISOString() }].slice(-20);
}

function recordVerify(project, runtimeDir, config, packet, args, digest, agent, external) {
  if (packet.state !== 'verifying') fail(`O pacote está em ${packet.state}; não aguarda verificação.`);
  const verifier = agent || packet.roles.verifier;
  const implementer = packet.implemented[packet.implemented.length - 1]?.agent || packet.roles.implementer;
  if (profileOf(config, packet).verifierMustDiffer && verifier === implementer) fail(`O verificador (${verifier}) não pode ser o implementador.`);
  if (digest !== packet.digest) fail('A árvore mudou depois da implementação registada; regista collab record --step implement.');
  const previous = packet.rounds[packet.rounds.length - 1];
  if (previous && previous.digest === digest) fail('Esta árvore já foi verificada; resultado reutilizado, nada a repetir.');
  const missing = missingSuites(config, packet, digest);
  if (packet.tests.some(test => test.digest === digest && test.environment === environment() && test.result === 'fail')) fail('Existem testes falhados no digest e ambiente atuais.');
  if (missing.length) fail(`Faltam testes aprovados neste digest: ${missing.join(', ')} (collab record --step test --suite X --result pass).`);
  if (!args.file) fail('Indica --file com o JSON do verificador ({summary, findings}).');
  const result = JSON.parse(fs.readFileSync(args.file, 'utf8'));
  if (!Array.isArray(result.findings) || result.findings.length > config.limits.maxFindingsPerRound) fail('Resultado de revisão excede o limite ou está inválido; pede revisão resumida.');
  const findings = clean(result.findings, config.limits.maxFindingsPerRound);
  const blockers = new Set(blocking(config, packet, findings).map(f => f.fp));
  const before = new Set(packet.rounds.flatMap(r => r.findings.filter(f => f.blocking).map(f => f.fp)));
  const repeated = [...blockers].filter(fp => before.has(fp));
  const round = { n: packet.rounds.length + 1, verifier, digest, summary: String(result.summary || '').slice(0, 400),
    findings: findings.map(f => ({ ...f, blocking: blockers.has(f.fp) })), at: new Date().toISOString() };
  packet.rounds.push(round);
  if (external) packet.externalCalls += 1;
  if (!blockers.size) { packet.state = 'done'; packet.reason = 'sem findings bloqueantes'; }
  else if (repeated.length) { packet.state = 'escalated'; packet.reason = `finding bloqueante repetido após retrabalho (${repeated.join(', ')})`; }
  else if (round.n >= packet.limits.maxRounds) { packet.state = 'escalated'; packet.reason = `rondas esgotadas (${packet.limits.maxRounds}) com findings bloqueantes`; }
  else rework(packet, `correções esgotadas (${packet.limits.maxRounds - 1}) com findings bloqueantes`);
}

/** Conta a correção: verificação e testes partilham o mesmo orçamento. */
function rework(packet, exhausted) {
  if ((packet.corrections || 0) >= packet.limits.maxRounds - 1) { packet.state = 'escalated'; packet.reason = exhausted; return; }
  packet.corrections = (packet.corrections || 0) + 1;
  packet.state = 'reworking';
}

function parseSuites(value) {
  if (value === undefined) return [];
  return [].concat(value).map(entry => {
    const at = typeof entry === 'string' ? entry.indexOf('=') : -1;
    const name = at > 0 ? entry.slice(0, at).trim() : '';
    const command = at > 0 ? entry.slice(at + 1).trim() : '';
    if (!ID.test(name) || !command) fail('--test tem a forma nome=comando.');
    return { name, command };
  });
}

/** Corre no coordenador os testes declarados pelo operador; o modelo não escolhe comandos nem declara resultados. */
function runSuites(project, runtimeDir, config, packet, timeout) {
  const digest = treeDigest(project, runtimeDir);
  if (digest !== packet.digest) fail('A árvore mudou desde a implementação; verifica o diff antes de continuar.');
  const env = claudeEnvironment();
  delete env.ANTHROPIC_API_KEY;
  for (const { name, command } of packet.suites || []) {
    if (testPassed(packet, name, digest)) continue;
    console.error(`collab: teste ${name}`);
    const result = spawnSync(command, { cwd: project, shell: true, encoding: 'utf8', timeout, maxBuffer: 16 * 1024 * 1024, env });
    if (result.error || result.status === null || result.status === 127 || result.status === 9009) fail(`O teste ${name} não chegou a correr (${result.error?.code || result.signal || result.status}); o passo fica pendente.`);
    if (treeDigest(project, runtimeDir) !== digest) fail(`O teste ${name} alterou a árvore; ignora os ficheiros gerados no .gitignore.`);
    recordStep(project, runtimeDir, config, packet, { suite: name, result: result.status === 0 ? 'pass' : 'fail' }, 'test');
    if (result.status !== 0) {
      packet.testFailure = { suite: name, output: `${result.stdout}\n${result.stderr}`.trim().slice(-600) };
      rework(packet, `correções esgotadas com o teste ${name} a falhar`);
      save(project, runtimeDir, config, packet);
      return false;
    }
    save(project, runtimeDir, config, packet);
  }
  return true;
}

function runStep(project, runtimeDir, config, packet, args) {
  const next = roleFor(config, packet);
  if (!next) fail(`O pacote está em ${packet.state}; sem passo a executar.`);
  const writable = ['implementing', 'reworking'].includes(packet.state);
  const plan = { id: packet.id, state: packet.state, ...next, executes: Boolean(args.execute), prompt: promptFor(config, packet, project, runtimeDir) };
  if (!args.execute) return { ...plan, note: 'Simulação; --execute autoriza a chamada ao agente externo.' };
  if (packet.externalCalls >= packet.limits.maxExternalCalls) fail('Limite de chamadas externas atingido; escala para o utilizador.');
  const timeout = Math.min(Math.max(Number(args['timeout-ms'] || 300000) || 300000, 10000), 900000);
  if (packet.state === 'verifying') {
    if (!runSuites(project, runtimeDir, config, packet, timeout)) return summary(config, packet, project, runtimeDir);
    const digest = treeDigest(project, runtimeDir);
    const missing = missingSuites(config, packet, digest);
    if (missing.length) fail(`Faltam testes aprovados: ${missing.join(', ')}`);
    if (packet.tests.some(test => test.digest === digest && test.environment === environment() && test.result === 'fail')) fail('Existem testes falhados no digest e ambiente atuais.');
  }
  const before = treeDigest(project, runtimeDir);
  assertSafeAgentChanges(project, `${runtimeDir}/state`);
  const schema = writable ? IMPLEMENT_SCHEMA : packet.state === 'planning' ? PLAN_SCHEMA : VERIFY_SCHEMA;
  // Count attempts before launching, including timeouts and quota failures.
  packet.externalCalls += 1;
  save(project, runtimeDir, config, packet);
  const instruction = writable ? `${plan.prompt} Nesta chamada usa apenas edição de ficheiros; o coordenador corre os testes e regista o pacote após a resposta. Devolve a nota estruturada.` : plan.prompt;
  const answer = runAgent(next.agent, project, runtimeDir, instruction, schema, timeout, writable);
  if (!writable && treeDigest(project, runtimeDir) !== before) fail('A árvore mudou durante a chamada: resultado descartado.');
  if (writable) {
    if (treeDigest(project, runtimeDir) === before) fail('A implementação não alterou a árvore; retoma ou regista manualmente.');
    recordStep(project, runtimeDir, config, packet, { note: answer.note, agent: next.agent }, 'implement');
  } else if (packet.state === 'planning') {
    recordStep(project, runtimeDir, config, packet, { plan: answer.plan, criteria: (answer.criteria || []).join(';') }, 'plan');
  } else {
    const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-collab-'));
    try {
      const file = path.join(tmp, 'verify.json');
      fs.writeFileSync(file, JSON.stringify(answer));
      recordStep(project, runtimeDir, config, packet, { file, agent: next.agent }, 'verify');
    } finally { fs.rmSync(tmp, { recursive: true, force: true }); }
  }
  save(project, runtimeDir, config, packet);
  return summary(config, packet, project, runtimeDir);
}

/** Encadeia os passos até done ou escalated; um erro deixa o pacote pronto a retomar. */
function runAll(project, runtimeDir, config, id, args) {
  let packet = load(project, runtimeDir, id);
  if (!packet.suites?.length) fail('--all exige testes: cria o pacote com collab start --test nome=comando.');
  while (roleFor(config, packet)) {
    console.error(`collab: ${packet.state} (${roleFor(config, packet).agent}), chamadas ${packet.externalCalls}/${packet.limits.maxExternalCalls}`);
    runStep(project, runtimeDir, config, packet, args);
    packet = load(project, runtimeDir, id);
  }
  return summary(config, packet, project, runtimeDir);
}

function withExecutionLock(project, runtimeDir, callback) {
  const lock = path.join(project, runtimeDir, 'state', 'collab', 'execution.lock');
  let fd;
  try { fd = fs.openSync(lock, 'wx', 0o600); } catch { fail('Já existe uma execução ativa ou interrompida. Confirma o processo antes de remover execution.lock.'); }
  try { fs.writeFileSync(fd, String(process.pid)); return callback(); }
  finally { fs.closeSync(fd); fs.unlinkSync(lock); }
}

export function collabCommand(project, args, runtimeDir) {
  const action = args._?.[0] || 'doctor';
  if (action === 'doctor') { console.log(JSON.stringify(doctor(), null, 2)); return; }
  const config = loadConfig(project, runtimeDir);
  if (action === 'profile') {
    if (args.set) {
      if (!config.profiles[args.set]) fail(`Perfil desconhecido: ${args.set}.`);
      const file = path.join(project, runtimeDir, 'state', 'collab', 'config.json');
      fs.mkdirSync(path.dirname(file), { recursive: true });
      const current = fs.existsSync(file) ? JSON.parse(fs.readFileSync(file, 'utf8')) : {};
      fs.writeFileSync(file, `${JSON.stringify({ ...current, default: args.set }, null, 2)}\n`);
      config.default = args.set;
    }
    console.log(JSON.stringify({ default: config.default, roles: config.roles, limits: config.limits, profiles: Object.fromEntries(Object.entries(config.profiles).map(([k, v]) => [k, v.summary])) }, null, 2));
    return;
  }
  if (action === 'start') { console.log(JSON.stringify(start(project, runtimeDir, config, args), null, 2)); return; }
  if (!['status', 'next', 'record', 'run'].includes(action)) fail('Usa collab doctor|profile|start|next|record|run|status.');
  const packet = load(project, runtimeDir, args.id);
  if (action === 'status' || action === 'next') { console.log(JSON.stringify(summary(config, packet, project, runtimeDir), null, 2)); return; }
  if (action === 'run') {
    if (!args.execute) { console.log(JSON.stringify(runStep(project, runtimeDir, config, packet, args), null, 2)); return; }
    withExecutionLock(project, runtimeDir, () => {
      const result = args.all
        ? runAll(project, runtimeDir, config, args.id, args)
        : runStep(project, runtimeDir, config, load(project, runtimeDir, args.id), args);
      console.log(JSON.stringify(result, null, 2));
      if (result.state === 'escalated') process.exitCode = 3;
    });
    return;
  }
  if (!STEPS.includes(args.step)) fail(`Usa --step ${STEPS.join('|')}.`);
  withExecutionLock(project, runtimeDir, () => {
    const current = load(project, runtimeDir, args.id);
    recordStep(project, runtimeDir, config, current, args, args.step);
    save(project, runtimeDir, config, current);
    console.log(JSON.stringify(summary(config, current, project, runtimeDir), null, 2));
    if (current.state === 'escalated') process.exitCode = 3;
  });
}
