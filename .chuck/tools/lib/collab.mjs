/** Colaboração entre agentes: perfis direct, collaborative e critical. Sem dependências nem rede por defeito. */
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import crypto from 'node:crypto';
import { spawnSync } from 'node:child_process';
import { resolveCodexInvocation, codexEnvironment, assertSafeAgentChanges, candidates, tryRun, newest, protectRoot, safePath } from './review.mjs';
import { normalizeRoute, checkObjective, refuseSecret, redactSecrets, redactDeep } from './inputs.mjs';

const ID = /^[A-Za-z0-9][A-Za-z0-9._-]{0,63}$/;
const SEVERITIES = ['critical', 'high', 'medium', 'low'];
const STEPS = ['plan', 'implement', 'test', 'verify'];
const AGENTS = ['codex', 'claude'];
const VERIFY_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['summary', 'criteriaEvaluated', 'unmetCriteria', 'findings', 'appliedMcps'],
  properties: {
    summary: { type: 'string' },
    criteriaEvaluated: { type: 'boolean' },
    unmetCriteria: { type: 'array', items: { type: 'string' } },
    appliedMcps: { type: 'array', items: { type: 'string' } },
    findings: { type: 'array', items: {
      type: 'object', additionalProperties: false, required: ['severity', 'material', 'file', 'line', 'message', 'recommendation'],
      properties: { severity: { type: 'string', enum: SEVERITIES }, file: { type: 'string' }, line: { type: ['integer', 'null'] },
        material: { type: 'boolean' },
        message: { type: 'string' }, recommendation: { type: 'string' } } } }
  }
};
const IMPLEMENT_SCHEMA = { type: 'object', additionalProperties: false, required: ['note', 'skills', 'mcps'], properties: {
  note: { type: 'string' },
  skills: { type: 'array', items: { type: 'string' } },
  mcps: { type: 'array', items: { type: 'object', additionalProperties: false, required: ['name', 'call', 'evidence'],
    properties: { name: { type: 'string' }, call: { type: 'string' }, evidence: { type: 'string' } } } }
} };
const PLAN_SCHEMA = {
  type: 'object', additionalProperties: false, required: ['plan', 'criteria'],
  properties: { plan: { type: 'string' }, criteria: { type: 'array', items: { type: 'string' } } }
};

function fail(message) { throw new Error(message); }
export const mergeList = (left = [], right = []) => [...new Map([...left, ...right].map(value => [JSON.stringify(value), value])).values()];
const sha = value => crypto.createHash('sha256').update(value).digest('hex');
const words = text => String(text).trim().split(/\s+/).filter(Boolean);
/** Cortado só depois de ocultar: um corte a meio separaria o segredo do que o denuncia. */
const scrub = text => redactSecrets(text);

/** O começo do objetivo para a instrução curta; quando não é o objetivo todo, diz-se. */
function preview(objective) {
  const short = Array.from(words(objective).slice(0, 40).join(' ')).slice(0, 300).join('');
  return short === objective ? short : `${short} […] (só o início; lê o campo objective do pacote todo)`;
}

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
    if (extra.default !== 'auto' && !config.profiles[extra.default]) fail(`Perfil desconhecido em config.json: ${extra.default}`);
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
  if (extra.maxExternalCalls !== undefined) {
    const calls = Number(extra.maxExternalCalls);
    if (!Number.isInteger(calls) || calls < 0 || calls > base.limits.maxExternalCalls) fail(`maxExternalCalls deve estar entre 0 e ${base.limits.maxExternalCalls}.`);
    config.limits.maxExternalCalls = calls;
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

export const packetFile = (project, runtimeDir, id) => {
  if (!ID.test(id || '')) fail('Indica --id com letras, números, ponto, hífen ou sublinhado (até 64).');
  return path.join(project, runtimeDir, 'state', 'collab', `${id}.json`);
};

export function load(project, runtimeDir, id) {
  const file = packetFile(project, runtimeDir, id);
  if (!fs.existsSync(file)) fail(`Pacote ${id} inexistente. Usa collab start.`);
  return JSON.parse(fs.readFileSync(file, 'utf8'));
}

export function save(project, runtimeDir, config, packet) {
  packet.updatedAt = new Date().toISOString();
  // Última barreira: o que os agentes, os testes ou a sessão devolveram não se grava com segredos.
  Object.assign(packet, redactDeep(packet));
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
const blocking = (config, packet, findings) => findings.filter(f => f.material || profileOf(config, packet).blockingSeverities.includes(f.severity));
const environment = () => `${process.platform}/${process.arch}/${process.version}/${process.env.CHUCK_TEST_ENVIRONMENT || 'default'}`;
const testPassed = (packet, suite, digest) => packet.tests.some(t => t.suite === suite && t.digest === digest && t.environment === environment() && t.result === 'pass');
const currentRound = packet => packet.rounds[packet.rounds.length - 1];

function missingSuites(config, packet, digest) {
  return [...new Set([...(profileOf(config, packet).requiredSuites || []), ...(packet.suites || []).map(suite => suite.name)])].filter(suite => !testPassed(packet, suite, digest));
}

function clean(findings, limit) {
  if (!Array.isArray(findings)) fail('findings deve ser uma lista.');
  return findings.slice(0, limit).map(f => {
    if (!f || !SEVERITIES.includes(f.severity) || typeof f.file !== 'string' || typeof f.message !== 'string' || path.isAbsolute(f.file) || f.file.includes('..')) fail('Finding inválido.');
    return { fp: fingerprint(f), severity: f.severity, material: f.material === true, file: f.file.replaceAll('\\', '/'), line: Number.isInteger(f.line) ? f.line : null,
      message: scrub(f.message).slice(0, 400), recommendation: scrub(f.recommendation || '').slice(0, 400) };
  });
}

/** Instrução curta para o próximo agente: cita o pacote em vez de repetir o contexto. */
export function promptFor(config, packet, project, runtimeDir) {
  const file = `${runtimeDir}/state/collab/${packet.id}.json`;
  const goal = preview(packet.objective);
  const rules = 'Não reexplores o repositório; confia no pacote. Não faças commit, push nem aplicação em produção.';
  let text;
  if (packet.state === 'planning') text = `Lê ${file}. Papel: planeador. Objetivo: ${goal}. Devolve um plano curto e critérios de aceitação verificáveis. Não edites ficheiros. ${rules}`;
  else if (packet.state === 'implementing') text = `Lê ${file}. Papel: implementador. Objetivo: ${goal}. Segue o plano e critérios; o coordenador valida os testes. ${rules}`;
  else if (packet.state === 'reworking' && packet.testFailure) {
    const tail = words(packet.testFailure.output).slice(-40).join(' ');
    text = `Lê ${file}. Papel: implementador. Corrige a causa da falha do teste ${packet.testFailure.suite}; não alteres o teste para o fazer passar. Fim da saída: ${tail}. ${rules}`;
  } else if (packet.state === 'reworking') {
    const open = currentRound(packet)?.findings.filter(f => f.blocking).slice(0, 5).map(f => `${f.file}: ${f.message.slice(0, 80)}`).join('; ');
    text = `Lê ${file}. Papel: implementador, ronda ${packet.rounds.length}. Corrige só estes findings bloqueantes: ${open}. Repete só os testes afetados. ${rules}`;
  } else if (packet.state === 'verifying') text = `Lê ${file}. Papel: verificador independente, só de leitura. Revê o diff Git face à base, todos os critérios e testes registados. Regista criteriaEvaluated e unmetCriteria; material=true para erros materiais, qualquer severidade. Skills e MCPs declarados sem trabalho correspondente vão para unmetCriteria; appliedMcps: só os MCPs cujo resultado vês usado. Devolve findings com ficheiro, linha e recomendação. ${rules}`;
  else text = `Pacote ${packet.id} em ${packet.state}. Sem passo seguinte automático.`;
  if (words(text).length > config.limits.promptWords) fail('Prompt acima do limite de palavras.');
  return text;
}

/** Só nomes que existem no catálogo: o verificador confronta-os com o trabalho feito. */
function parseSkills(project, runtimeDir, value) {
  const names = [...new Set(String(value || '').split(',').map(name => name.trim()).filter(Boolean))];
  for (const name of names) {
    if (!/^[a-z0-9-]{1,64}$/.test(name) || !fs.existsSync(path.join(project, runtimeDir, 'skills', name, 'SKILL.md'))) fail(`Skill desconhecida: ${name}.`);
  }
  return names;
}

/** MCPs chamados pelo implementador: nome, chamada e evidência do que foi usado. «Aplicado» é o verificador que o diz.
 * Aceita a lista, o JSON da lista ou o caminho de um ficheiro com ele. */
function parseMcps(value) {
  if (value === undefined || value === '') return [];
  let list = value;
  if (typeof value === 'string') {
    const text = value.trim().startsWith('[') ? value : fs.existsSync(value) ? fs.readFileSync(value, 'utf8') : '';
    try { list = JSON.parse(text); } catch { fail('--mcps é uma lista JSON de {name, call, evidence}, ou o ficheiro que a tem.'); }
  }
  if (!Array.isArray(list) || list.length > 20) fail('--mcps é uma lista de até 20 chamadas.');
  return list.map(item => {
    const { name, call, evidence } = item || {};
    if (typeof name !== 'string' || !/^[a-z0-9_-]{1,64}$/i.test(name)) fail(`MCP inválido: ${name}.`);
    if (![call, evidence].every(text => typeof text === 'string' && text.trim())) fail(`O MCP ${name} exige a chamada feita e a evidência do que foi usado.`);
    return { name, call: scrub(call).slice(0, 200), evidence: scrub(evidence).slice(0, 200) };
  });
}

function roleFor(config, packet) {
  const map = { planning: 'planner', implementing: 'implementer', reworking: 'implementer', verifying: 'verifier' };
  const role = map[packet.state];
  if (!role) return null;
  const agent = packet.roles[role];
  const lastImplementer = packet.implemented.at(-1)?.agent;
  return { role, agent: role === 'verifier' && agent === lastImplementer ? AGENTS.find(candidate => candidate !== lastImplementer) : agent };
}

// ---- adaptadores -----------------------------------------------------------------------------
const selected = new Map();
function probe(name, args, diagnostics = []) {
  const key = `${name}|${process.env[`CHUCK_${name.toUpperCase()}_BIN`] || ''}|${process.env.PATH || process.env.Path || ''}`;
  if (!selected.has(key)) {
    const found = name === 'codex' ? newest(name, diagnostics) : candidates(name).reduce((hit, command) => hit || tryRun(name, command, ['--version'], diagnostics), null);
    if (!found) return null;
    selected.set(key, found);
  }
  const chosen = selected.get(key);
  return args[0] === '--version' ? chosen : tryRun(name, chosen.command, args, diagnostics);
}

export function doctor() {
  const need = { codex: ['--sandbox', '--output-schema', '--ephemeral'], claude: ['--print', '--settings', '--json-schema', '--tools', '--permission-mode'] };
  const report = { adapters: {}, manual: { available: true, note: 'Passa o pacote entre sessões com collab next e collab record.' },
    notProven: ['autenticação dos agentes', 'execução ponta a ponta', 'quota disponível'], modelCalls: false };
  for (const name of AGENTS) {
    const diagnostics = [];
    const version = probe(name, ['--version'], diagnostics);
    if (!version) {
      const blocked = diagnostics.some(code => ['EPERM', 'EACCES'].includes(code));
      report.adapters[name] = { installed: blocked ? null : false, automatic: false, hint: blocked ? 'A sessão bloqueia a sondagem de subprocessos; instalação não confirmada.' : `Define CHUCK_${name.toUpperCase()}_BIN com o executável ou põe-o no PATH.` };
      continue;
    }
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
  for (const key of ['PATH', 'Path']) if (env[key] !== undefined) env[key] = safePath(env[key]);
  return env;
}

function failureReason(result) {
  const diagnostic = String(result.stderr || '') + String(result.stdout || '');
  if (result.error?.code === 'ETIMEDOUT') return 'timeout';
  if (/unknown variant|failed to decode models|requires a newer version/i.test(diagnostic)) return `versão desatualizada do cliente; atualiza-o ou indica outro em CHUCK_CODEX_BIN`;
  if (/quota|rate limit|usage limit|insufficient credits|429/i.test(diagnostic)) return 'quota/limite';
  if (/unauthorized|authentication|login required|not logged in|please log in|not authenticated|invalid api key|401/i.test(diagnostic)) return 'autenticação';
  if (/sandbox|access.denied|permission denied/i.test(diagnostic)) return 'sandbox/permissão';
  if (/network|connect|socket|dns|timed out/i.test(diagnostic)) return 'conectividade';
  if (/schema|invalid argument|unexpected argument/i.test(diagnostic)) return 'interface/esquema';
  return result.error?.code || `exit ${result.status}`;
}

/** A mensagem do `JSON.parse` cita a resposta: nunca se deixa sair. */
function parseAnswer(source, read) {
  try { return JSON.parse(read()); } catch { fail(`${source} não devolveu JSON válido; o passo fica pendente.`); }
}

function runAgent(agent, project, runtimeDir, prompt, schema, timeout, writable, found) {
  const tmp = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-collab-'));
  try {
    if (agent === 'codex') {
      const schemaFile = path.join(tmp, 'schema.json');
      const answer = path.join(tmp, 'answer.json');
      fs.writeFileSync(schemaFile, JSON.stringify(schema));
      const result = spawnSync(found.invocation.binary, [...found.invocation.prefix, 'exec', '--ephemeral', '--sandbox', writable ? 'workspace-write' : 'read-only', '--output-schema', schemaFile, '--output-last-message', answer, '-'],
        { cwd: project, input: prompt, encoding: 'utf8', timeout, maxBuffer: 4 * 1024 * 1024, env: { ...codexEnvironment(), CHUCK_REFERENCE_SENT: '1' } });
      if (result.error || result.status !== 0) fail(`Codex não concluiu (${failureReason(result)}); o passo fica pendente.`);
      return parseAnswer('Codex', () => fs.readFileSync(answer, 'utf8'));
    }
    const settings = path.join(project, runtimeDir, 'adapters', 'claude', 'settings.json');
    if (!fs.existsSync(settings)) fail('Falta o adaptador Claude (settings.json); sem proteções não há chamada.');
    const tools = writable ? 'Read,Grep,Glob,Edit,Write' : 'Read,Grep,Glob';
    const result = spawnSync(found.invocation.binary, [...found.invocation.prefix, '--print', '--settings', settings, '--output-format', 'json', '--json-schema', JSON.stringify(schema), '--tools', tools, '--allowedTools', tools, '--permission-mode', writable ? 'acceptEdits' : 'default', '--no-session-persistence'],
      { cwd: project, input: prompt, encoding: 'utf8', timeout, maxBuffer: 4 * 1024 * 1024, env: { ...claudeEnvironment(), CHUCK_REFERENCE_SENT: '1' } });
    if (result.error || result.status !== 0) fail(`Claude Code não concluiu (${failureReason(result)}); o passo fica pendente.`);
    const data = parseAnswer('Claude Code', () => result.stdout);
    if (data.is_error || !data.structured_output) fail('Claude Code devolveu um erro.');
    return data.structured_output;
  } finally { fs.rmSync(tmp, { recursive: true, force: true }); }
}

// ---- memória ---------------------------------------------------------------------------------
/** Consulta ou regista a memória do projeto (`graph brief|learn`). É um apoio: se falhar, a colaboração segue. */
export function memory(project, runtimeDir, args, input) {
  const script = path.join(project, runtimeDir, 'tools', 'graph', 'cli.py');
  // Com a memória desligada, o `brief` continua a indicar skills e MCPs; nada se lê nem se escreve.
  const off = process.env.CHUCK_MEMORY === 'off';
  if ((off && !['brief', 'skills'].includes(args[0])) || !fs.existsSync(script)) return null;
  if (off && args[0] === 'brief') args = [...args, '--no-memory'];
  const pythons = process.env.CHUCK_GRAPH_PYTHON ? [process.env.CHUCK_GRAPH_PYTHON]
    : process.platform === 'win32' ? ['python', 'py'] : ['python3', 'python'];
  for (const python of pythons) {
    const child = spawnSync(python, ['-B', script, '--project', project, ...args], { cwd: project, input, encoding: 'utf8', timeout: 60000, maxBuffer: 1024 * 1024 });
    if (child.error?.code === 'ENOENT') continue;
    if (child.error || child.status !== 0) return null;
    try { return JSON.parse(child.stdout); } catch { return null; }
  }
  return null;
}

/** Aprendizagens, skills e MCPs do pedido. O grafo já os envia: não se repetem. */
function briefing(project, runtimeDir, args, objective, options = []) {
  if (process.env.CHUCK_MEMORY_CALLER === 'graph' || !objective) return '';
  const context = [['--intent', args.intent], ['--domain', args.domain], ['--target-environment', args.environment]]
    .flatMap(([option, value]) => typeof value === 'string' && value ? [option, value] : []);
  return memory(project, runtimeDir, ['brief', '--file', '-', ...context, ...options], objective)?.text || '';
}

/** O cliente em que o agente atual corre, quando o ambiente o diz. */
const currentClient = () => process.env.CLAUDECODE ? 'claude' : process.env.CODEX_THREAD_ID || process.env.CODEX_SANDBOX ? 'codex' : null;

/** Os MCPs que o routing pede, vistos do cliente do agente que vai trabalhar: um não tem os do outro. */
function clientMcps(project, runtimeDir, packet, agent, check) {
  const context = [['--domain', packet.domain], ['--intent', packet.route?.intent]].flatMap(([option, value]) => value ? [option, value] : []);
  const found = memory(project, runtimeDir, ['skills', '--client', agent, ...(check ? ['--check'] : []), ...context, '--file', '-'], packet.objective);
  const states = (found?.mcps || []).slice(0, 3).map(mcp => `${mcp.name} ${mcp.available === true ? 'disponível'
    : !mcp.configured ? `não configurado, usa ${mcp.alternative}`
      : mcp.available === false ? `indisponível, usa ${mcp.alternative}` : `configurado sem confirmação, se falhar ${mcp.alternative}`}`);
  return states.length ? `\n<mcps cliente="${agent}">\n${states.join('; ')}\n</mcps>` : '';
}

const shortHead = project => git(project, ['rev-parse', '--short=12', 'HEAD']).toString().trim();

/** Um pedido direto não tem pacote: o desfecho declarado, com a sua evidência, vai para a memória. */
function directResult(project, runtimeDir, args) {
  const objective = checkObjective(typeof args['objective-file'] === 'string' ? fs.readFileSync(args['objective-file'], 'utf8') : args.objective);
  if (!['pass', 'fail'].includes(args.result)) fail('Indica --result pass|fail.');
  if (typeof args.evidence !== 'string' || !args.evidence.trim()) fail('Indica --evidence: o teste, o diff ou a observação que o mostra.');
  const summary = objective.replace(/\s+/g, ' ').slice(0, 300);
  // Um sucesso sem a correção, ou uma falha sem a causa, não ensina nada a quem vier depois.
  const field = args.result === 'pass' ? 'fix' : 'cause';
  if (typeof args[field] !== 'string' || !args[field].trim()) fail(`Indica --${field}: ${field === 'fix' ? 'o que resolveu' : 'porque falhou'}.`);
  const [explained, prevention] = [args[field], args.prevention].map(value => scrub(typeof value === 'string' ? value : '').slice(0, 400));
  const entry = { situation: summary, action: objective, outcome: args.result === 'pass' ? 'success' : 'failure', evidence: [scrub(args.evidence).slice(0, 300)],
    [field]: explained, ...(prevention && { prevention }),
    ...(typeof args.domain === 'string' && { domain: args.domain }), ...(typeof args.environment === 'string' && { environment: args.environment }) };
  return { recorded: memory(project, runtimeDir, ['record', '--file', '-'], JSON.stringify(entry))?.id || null };
}

const LEARNS = ['done', 'escalated', 'reworking'];

// ---- comandos --------------------------------------------------------------------------------
function start(project, runtimeDir, config, raw) {
  const args = normalizeRoute(raw);
  if (args.profile && !config.profiles[args.profile]) fail(`Perfil desconhecido: ${args.profile}.`);
  const operational = selectProfile(args) === 'critical';
  const requested = args.profile || (args.complexity || args.intent || args.risk || args.environment || config.default === 'auto' ? selectProfile(args) : config.default);
  // Sem orçamento, o perfil mantém-se: a verificação fica pendente em vez de ser dispensada.
  const profile = operational ? 'critical' : requested;
  if (!config.profiles[profile]) fail(`Perfil desconhecido: ${profile}. Usa ${Object.keys(config.profiles).join(', ')}.`);
  if (!config.profiles[profile].packet) {
    // Um pedido direto também começa pelo que já se sabe.
    const asked = typeof args['objective-file'] === 'string' ? fs.readFileSync(args['objective-file'], 'utf8') : args.objective;
    const client = currentClient();
    const known = briefing(project, runtimeDir, args, typeof asked === 'string' ? asked : '', client ? ['--client', client] : ['--no-mcps']);
    return { profile, packet: false, next: 'implementa e testa; sem pacote nem chamadas externas. No fim: collab record --step result --result pass|fail --objective "..." --evidence "..." --fix "..." (pass) ou --cause "..." (fail) [--prevention "..."].',
      ...(known && { reference: known }) };
  }
  const file = packetFile(project, runtimeDir, args.id);
  if (fs.existsSync(file)) fail(`O pacote ${args.id} já existe; usa collab status.`);
  const objective = checkObjective(typeof args['objective-file'] === 'string'
    ? fs.readFileSync(args['objective-file'], 'utf8') : args.objective);
  // O que o grafo sugere vai à parte: o objetivo fica exatamente como foi pedido.
  const given = typeof args['reference-file'] === 'string' ? fs.readFileSync(args['reference-file'], 'utf8') : args.reference || '';
  // Uma referência longa não pode expulsar o encaminhamento: cada uma tem lugar nos 1000 caracteres.
  const provided = scrub(given);
  // O briefing reparte o espaço que sobra pelas suas secções; os MCPs vão por cliente, com cada chamada.
  const known = scrub(briefing(project, runtimeDir, args, objective, ['--no-mcps', '--limit', String(999 - Math.min(provided.length, 300))]));
  const kept = provided.slice(0, Math.max(300, 999 - known.length));
  const reference = [kept, known.slice(0, 999 - kept.length)].filter(Boolean).join(' ');
  refuseSecret('--contract', args.contract || '');
  for (const entry of [].concat(args.test ?? [])) refuseSecret('--test', entry);
  for (const field of config.profiles[profile].requiredFields || []) {
    if (typeof args[field] !== 'string' || !args[field].trim()) fail(`O perfil ${profile} exige --${field}.`);
  }
  const packet = {
    version: 2, id: args.id, uid: crypto.randomUUID(), profile, objective, ...(reference && { reference }), contract: args.contract || null, risk: args.risk || null,
    ...(typeof args.domain === 'string' && /^[a-z0-9-]{1,40}$/i.test(args.domain) && { domain: args.domain }),
    ...(typeof args.environment === 'string' && { environment: args.environment }),
    // Um pacote do grafo tem a origem no ficheiro do grafo; a rota guardada aqui não a substitui.
    ...(process.env.CHUCK_MEMORY_CALLER === 'graph' && { caller: 'graph' }),
    route: Object.fromEntries(['intent', 'complexity', 'risk', 'environment'].filter(name => typeof args[name] === 'string').map(name => [name, args[name]])),
    base: git(project, ['rev-parse', 'HEAD']).toString().trim(), digest: treeDigest(project, runtimeDir), state: 'planning',
    roles: { ...config.roles }, plan: null, criteria: [], implemented: [], tests: [], rounds: [], externalCalls: 0,
    limits: { maxRounds: config.limits.maxRounds, maxExternalCalls: config.limits.maxExternalCalls },
    suites: parseSuites(args.test), corrections: 0,
    createdAt: new Date().toISOString()
  };
  if (!profileOf(config, packet).steps.includes('plan')) packet.state = 'implementing';
  save(project, runtimeDir, config, packet);
  return { ...summary(config, packet, project, runtimeDir), ...(reference && { reference }) };
}

export function selectProfile(args) {
  // Normaliza antes de decidir: `HIGH`, `Critical` ou `prod` pesam como as formas canónicas.
  const { risk, environment, intent, complexity } = normalizeRoute(args);
  if (risk === 'high' || risk === 'critical' || environment === 'production' || intent === 'deploy') return 'critical';
  if (intent === 'consultation' || intent === 'diagnosis') return 'direct';
  return ['medium', 'complex'].includes(complexity) ? 'collaborative' : 'direct';
}

const isTracked = (project, relative) => spawnSync('git', ['ls-files', '--error-unmatch', relative], { cwd: project }).status === 0;

/** As permissões locais mais as canónicas, sem repetir e sem modo que as contorne. Comum ao PC e à VM. */
export function claudePermissions(current, canonical) {
  const permissions = { ...canonical, ...current, defaultMode: current?.defaultMode === 'plan' ? 'plan' : 'default' };
  for (const key of ['deny', 'allow', 'ask']) permissions[key] = mergeList(current?.[key], canonical?.[key]);
  return permissions;
}

/** Grava com cópia do anterior; sem mudança não escreve. */
export function writeSettings(file, value) {
  const output = `${JSON.stringify(value, null, 2)}\n`;
  if (fs.existsSync(file) && fs.readFileSync(file, 'utf8') === output) return;
  fs.mkdirSync(path.dirname(file), { recursive: true });
  if (fs.existsSync(file)) fs.copyFileSync(file, `${file}.chuck-backup-${Date.now()}`, fs.constants.COPYFILE_EXCL);
  fs.writeFileSync(file, output, { mode: 0o600 });
}

/** Materializa o adaptador canónico no local que Claude Code carrega ao arrancar diretamente. */
export function activateClaude(project, runtimeDir = '.chuck', development = fs.existsSync(path.join(project, '.git'))) {
  const directory = path.join(project, '.claude');
  const target = path.join(directory, 'settings.json');
  const localTarget = path.join(directory, 'settings.local.json');
  const ignore = path.join(project, '.gitignore');
  const adapter = development ? 'settings.json' : 'settings.executor.json';
  if ([directory, target, localTarget, ignore].some(file => fs.lstatSync(file, { throwIfNoEntry: false })?.isSymbolicLink())) fail('Configuração Claude ligada externamente; ativação recusada.');
  const canonical = JSON.parse(fs.readFileSync(path.join(project, runtimeDir, 'adapters', 'claude', adapter), 'utf8'));
  // Um settings.json versionado é a projeção para a Cloud (`cloud enable`): as regras desta máquina vão para o local.
  const published = isTracked(project, '.claude/settings.json');
  const localPublished = isTracked(project, '.claude/settings.local.json');
  const merged = published ? localTarget : target;
  const current = fs.existsSync(merged) ? JSON.parse(fs.readFileSync(merged, 'utf8')) : {};
  const local = !published && fs.existsSync(localTarget) ? JSON.parse(fs.readFileSync(localTarget, 'utf8')) : null;
  const permissions = claudePermissions(current.permissions, canonical.permissions);
  const hooks = { ...current.hooks };
  for (const [event, values] of Object.entries(canonical.hooks)) hooks[event] = mergeList(hooks[event], values);
  const settings = { ...canonical, ...current, permissions, hooks, disableAllHooks: false };
  // Existing sandbox rules are preserved; the executor's required sandbox cannot be disabled.
  if (canonical.sandbox) {
    settings.sandbox = { ...current.sandbox, ...canonical.sandbox, filesystem: { ...current.sandbox?.filesystem, ...canonical.sandbox.filesystem }, credentials: { ...current.sandbox?.credentials, ...canonical.sandbox.credentials } };
    for (const key of ['denyRead', 'denyWrite']) settings.sandbox.filesystem[key] = mergeList(current.sandbox?.filesystem?.[key], canonical.sandbox.filesystem[key]);
    for (const key of ['files', 'envVars']) settings.sandbox.credentials[key] = mergeList(current.sandbox?.credentials?.[key], canonical.sandbox.credentials[key]);
  }
  let tightened = false;
  if (local) {
    const before = JSON.stringify(local);
    if (local.disableAllHooks === true) local.disableAllHooks = false;
    if (local.permissions?.defaultMode === 'bypassPermissions') local.permissions.defaultMode = 'default';
    if (settings.sandbox?.enabled && local.sandbox) {
      local.sandbox.enabled = true;
      if (settings.sandbox.failIfUnavailable) local.sandbox.failIfUnavailable = true;
      if (settings.sandbox.allowUnsandboxedCommands === false) local.sandbox.allowUnsandboxedCommands = false;
    }
    tightened = JSON.stringify(local) !== before;
  }
  // Decide-se antes de escrever: um ficheiro versionado não recebe regras desta máquina.
  if (localPublished && (published || tightened)) fail('.claude/settings.local.json está versionado; retira-o do Git antes de ativar. Nada foi alterado.');
  writeSettings(merged, settings);
  if (tightened) writeSettings(localTarget, local);
  const ignored = fs.existsSync(ignore) ? fs.readFileSync(ignore, 'utf8') : '';
  const lines = ignored.split(/\r?\n/);
  if (!['/.claude/', '.claude/', '/.claude/*'].some(rule => lines.includes(rule))) {
    const rules = [...(published ? [] : ['/.claude/settings.json']), ...(localPublished ? [] : ['/.claude/settings.local.json']),
      '/.claude/settings*.chuck-backup-*'].filter(rule => !lines.includes(rule));
    if (rules.length) fs.appendFileSync(ignore, `${ignored && !ignored.endsWith('\n') ? '\n' : ''}${rules.join('\n')}\n`);
  }
}

/** O Claude lê o hook do adaptador; o Codex precisa dele em `.codex/hooks.json`, que fica local por ter um caminho
 * desta máquina. O Codex só o corre depois de o utilizador o aprovar em `/hooks`. */
export function activateCodex(project, runtimeDir = '.chuck') {
  const handler = path.join(project, runtimeDir, 'extensions', 'hooks', 'memory-recall', 'handler.mjs');
  if (!fs.existsSync(handler)) return false;
  const directory = path.join(project, '.codex');
  const target = path.join(directory, 'hooks.json');
  if ([directory, target].some(file => fs.lstatSync(file, { throwIfNoEntry: false })?.isSymbolicLink())) fail('Configuração Codex ligada externamente; ativação recusada.');
  if (spawnSync('git', ['ls-files', '--error-unmatch', '.codex/hooks.json'], { cwd: project }).status === 0) {
    console.error('.codex/hooks.json está versionado: não se escrevem caminhos desta máquina. Regista o hook em ~/.codex/hooks.json.');
    return false;
  }
  const current = fs.existsSync(target) ? JSON.parse(fs.readFileSync(target, 'utf8')) : {};
  const command = `node "${handler.replaceAll('\\', '/')}" --client codex`;
  const managed = hook => new RegExp(`^node "[^"]*/\\${runtimeDir}/extensions/hooks/memory-recall/handler\\.mjs" --client codex$`).test(String(hook.command || ''));
  // Só sai o comando que é do Chuck: um grupo pode ter também comandos do utilizador.
  const others = (current.hooks?.UserPromptSubmit || []).flatMap(entry => {
    const kept = (entry.hooks || []).filter(hook => !managed(hook));
    return kept.length || !entry.hooks?.length ? [{ ...entry, hooks: kept }] : [];
  });
  const ignore = path.join(project, '.gitignore');
  const ignored = fs.existsSync(ignore) ? fs.readFileSync(ignore, 'utf8') : '';
  const lines = ignored.split(/\r?\n/);
  if (!lines.includes('/.codex/') && !lines.includes('.codex/')) {
    const rules = ['/.codex/hooks.json', '/.codex/hooks.json.chuck-backup-*'].filter(rule => !lines.includes(rule));
    if (rules.length) fs.appendFileSync(ignore, `${ignored && !ignored.endsWith('\n') ? '\n' : ''}${rules.join('\n')}\n`);
  }
  // A exclusão confere-se no próprio Git: uma regra posterior com `!` anula a que se acrescentou.
  const git = (...args) => spawnSync('git', args, { cwd: project }).status;
  if (git('rev-parse', '--is-inside-work-tree') === 0
      && ['.codex/hooks.json', '.codex/hooks.json.chuck-backup-0'].some(file => git('check-ignore', '-q', '--no-index', file) !== 0)) {
    console.error('O Git não ignora .codex/hooks.json: não se escrevem caminhos desta máquina. Corrige o .gitignore e ativa de novo.');
    return false;
  }
  const settings = { ...current, hooks: { ...current.hooks, UserPromptSubmit: [...others, { hooks: [{ type: 'command', command, timeout: 20 }] }] } };
  const output = `${JSON.stringify(settings, null, 2)}\n`;
  fs.mkdirSync(directory, { recursive: true });
  if (!fs.existsSync(target) || fs.readFileSync(target, 'utf8') !== output) {
    if (fs.existsSync(target)) fs.copyFileSync(target, `${target}.chuck-backup-${Date.now()}`, fs.constants.COPYFILE_EXCL);
    fs.writeFileSync(target, output, { mode: 0o600 });
  }
  return true;
}

/** Os ficheiros nativos são apenas adaptadores para o contrato único em .chuck. */
export function activateEntrypoints(project, runtimeDir = '.chuck', development = fs.existsSync(path.join(project, '.git'))) {
  activateClaude(project, runtimeDir, development);
  if (development) activateCodex(project, runtimeDir);
  const file = path.join(project, 'AGENTS.md');
  if (fs.lstatSync(file, { throwIfNoEntry: false })?.isSymbolicLink()) fail('Entrypoint Codex ligado externamente; ativação recusada.');
  const current = fs.existsSync(file) ? fs.readFileSync(file, 'utf8') : '';
  if (current.includes(`${runtimeDir}/AGENTS.md`)) return;
  const entrypoint = fs.readFileSync(path.join(project, runtimeDir, 'agent-entrypoint.md'), 'utf8').trim();
  fs.writeFileSync(file, `${current ? `${current.trimEnd()}\n\n` : ''}${entrypoint}\n`, 'utf8');
}

function summary(config, packet, project, runtimeDir) {
  const digest = treeDigest(project, runtimeDir);
  const next = roleFor(config, packet);
  const stale = packet.state === 'done' && digest !== packet.digest;
  return { id: packet.id, profile: packet.profile, state: stale ? 'stale' : packet.state, round: packet.rounds.length, maxRounds: packet.limits.maxRounds,
    externalCalls: `${packet.externalCalls}/${Math.min(packet.limits.maxExternalCalls, config.limits.maxExternalCalls)}`, digestChanged: digest !== packet.digest,
    testsCurrent: packet.tests.filter(test => test.digest === digest && test.environment === environment()).map(({suite, result}) => ({suite, result})),
    next: next ? { ...next, prompt: promptFor(config, packet, project, runtimeDir) + clientMcps(project, runtimeDir, packet, next.agent, false) } : null, reason: stale ? 'A árvore mudou após a verificação; a conclusão perdeu validade.' : packet.reason || null };
}

function recordStep(project, runtimeDir, config, packet, args, step) {
  const digest = treeDigest(project, runtimeDir);
  const external = args.external === true;
  if (external && packet.externalCalls >= Math.min(packet.limits.maxExternalCalls, config.limits.maxExternalCalls)) fail('Limite de chamadas externas atingido.');
  const agent = args.agent;
  if (agent !== undefined && !AGENTS.includes(agent)) fail(`--agent: ${AGENTS.join(' ou ')}.`);
  if (step === 'plan') {
    if (packet.state !== 'planning') fail(`O pacote está em ${packet.state}; o plano já foi registado.`);
    if (typeof args.plan !== 'string' || !args.plan.trim()) fail('Indica --plan.');
    const plan = scrub(args.plan).trim();
    if (plan.length > 12000) fail('O plano excede 12000 caracteres; resume-o sem perder requisitos.');
    packet.plan = plan;
    packet.planner = agent || packet.roles.planner;
    const criteria = scrub(args.criteria || '').split(';').map(x => x.trim()).filter(Boolean);
    if (criteria.length > 40) fail('Mais de 40 critérios de aceitação; agrupa-os sem retirar requisitos.');
    packet.criteria = criteria;
    packet.state = 'implementing';
    if (external) packet.externalCalls += 1;
  } else if (step === 'implement') {
    if (!['implementing', 'reworking'].includes(packet.state)) fail(`O pacote está em ${packet.state}; não aguarda implementação.`);
    const last = packet.implemented[packet.implemented.length - 1];
    if (packet.state === 'reworking' && digest === packet.digest) fail('A árvore não mudou desde a verificação: não há retrabalho a verificar.');
    if (last && last.digest === digest) fail('A árvore não mudou desde a última implementação registada.');
    const skills = parseSkills(project, runtimeDir, args.skills);
    const mcps = parseMcps(args.mcps);
    packet.implemented.push({ agent: agent || packet.roles.implementer, digest, note: scrub(args.note || '').slice(0, 400), ...(skills.length && { skills }), ...(mcps.length && { mcps }), at: new Date().toISOString() });
    packet.digest = digest;
    packet.state = 'verifying';
    delete packet.testFailure;
    if (external) packet.externalCalls += 1;
  } else if (step === 'test') {
    if (typeof args.suite !== 'string' || !['pass', 'fail'].includes(args.result)) fail('Indica --suite e --result pass|fail.');
    if (packet.state !== 'verifying' || digest !== packet.digest) fail('O teste exige implementação registada no digest atual.');
    refuseSecret('--suite', args.suite);
    packet.tests = packet.tests.filter(t => !(t.suite === args.suite && t.digest === digest && t.environment === environment()));
    packet.tests.push({ suite: args.suite, digest, environment: environment(), result: args.result, source: args.source || 'session', at: new Date().toISOString(),
      // Cada falha guarda a sua causa e a revisão: a correção apaga `testFailure`, não o que se aprendeu.
      ...(args.result === 'fail' && { output: scrub(args.note || '').slice(-600), head: shortHead(project) }) });
    if (args.result === 'fail') {
      packet.testFailure = { suite: args.suite, output: scrub(args.note || '').slice(-600) };
      rework(packet, `correções esgotadas com o teste ${args.suite} a falhar`);
    }
  } else {
    recordVerify(project, runtimeDir, config, packet, args, digest, agent, external);
  }
  if (step !== 'test') packet.history = [...(packet.history || []), { step, at: new Date().toISOString() }].slice(-20);
  if (step !== 'test') delete packet.pendingAttempt;
}

function recordVerify(project, runtimeDir, config, packet, args, digest, agent, external) {
  if (packet.state !== 'verifying') fail(`O pacote está em ${packet.state}; não aguarda verificação.`);
  const verifier = agent || roleFor(config, packet).agent;
  const implementer = packet.implemented[packet.implemented.length - 1]?.agent || packet.roles.implementer;
  if (profileOf(config, packet).verifierMustDiffer && verifier === implementer) fail(`O verificador (${verifier}) não pode ser o implementador.`);
  if (digest !== packet.digest) fail('A árvore mudou depois da implementação registada; regista collab record --step implement.');
  const previous = packet.rounds[packet.rounds.length - 1];
  if (previous && previous.digest === digest) fail('Esta árvore já foi verificada; resultado reutilizado, nada a repetir.');
  const missing = missingSuites(config, packet, digest);
  if (packet.tests.some(test => test.digest === digest && test.environment === environment() && test.result === 'fail')) fail('Existem testes falhados no digest e ambiente atuais.');
  if (missing.length) fail(`Faltam testes aprovados neste digest: ${missing.join(', ')} (collab record --step test --suite X --result pass).`);
  if (!args.file) fail('Indica --file com o JSON do verificador ({summary, findings}).');
  const result = parseAnswer('O ficheiro de verificação', () => fs.readFileSync(args.file, 'utf8'));
  if (!Array.isArray(result.findings) || result.findings.length > config.limits.maxFindingsPerRound) fail('Resultado de revisão excede o limite ou está inválido; pede revisão resumida.');
  if (packet.version >= 2 && (typeof result.criteriaEvaluated !== 'boolean' || !Array.isArray(result.unmetCriteria) || !result.unmetCriteria.every(value => typeof value === 'string'))) fail('Revisão sem avaliação explícita dos critérios de aceitação.');
  const findings = clean(result.findings, config.limits.maxFindingsPerRound);
  const unmet = result.criteriaEvaluated === false ? ['Critérios não avaliados', ...(result.unmetCriteria || [])] : (result.unmetCriteria || []);
  if (unmet.length + findings.length > config.limits.maxFindingsPerRound) fail('Demasiados requisitos incumpridos ou findings.');
  findings.push(...clean(unmet.map(message => ({ severity: 'high', material: true, file: '.', line: null, message, recommendation: 'Cumprir o critério e verificar novamente.' })), config.limits.maxFindingsPerRound));
  const blockers = new Set(blocking(config, packet, findings).map(f => f.fp));
  const before = new Set(packet.rounds.flatMap(r => r.findings.filter(f => f.blocking).map(f => f.fp)));
  const repeated = [...blockers].filter(fp => before.has(fp));
  // Aplicado só o que foi declarado como chamado e o verificador confirma.
  const called = new Set(packet.implemented.flatMap(item => (item.mcps || []).map(mcp => mcp.name)));
  const applied = [...new Set(Array.isArray(result.appliedMcps) ? result.appliedMcps : [])].filter(name => called.has(name));
  const round = { n: packet.rounds.length + 1, verifier, digest, head: shortHead(project), ...(applied.length && { applied }), summary: scrub(result.summary || '').slice(0, 400),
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
  const seen = new Set();
  return [].concat(value).map(entry => {
    const at = typeof entry === 'string' ? entry.indexOf('=') : -1;
    const name = at > 0 ? entry.slice(0, at).trim() : '';
    const command = at > 0 ? entry.slice(at + 1).trim() : '';
    if (!ID.test(name) || !command) fail('--test tem a forma nome=comando.');
    let argv = null;
    if (command.startsWith('[')) {
      try { argv = JSON.parse(command); } catch { fail('Argumentos JSON inválidos em --test.'); }
      if (!Array.isArray(argv) || !argv.length || !argv.every(arg => typeof arg === 'string' && !arg.includes('\0'))) fail('O teste exige um array de argumentos.');
    }
    // Os resultados identificam-se pelo nome: uma segunda suite homónima passaria sem correr.
    if (seen.has(name)) fail(`Suite repetida em --test: ${name}.`);
    seen.add(name);
    return { name, command, argv };
  });
}

/** O coordenador usa apenas um executor isolado; a sessão ativa pode fornecer evidência alternativa. */
function runSuites(project, runtimeDir, config, packet, timeout) {
  const digest = treeDigest(project, runtimeDir);
  if (digest !== packet.digest) fail('A árvore mudou desde a implementação; verifica o diff antes de continuar.');
  for (const { name, argv } of packet.suites || []) {
    if (testPassed(packet, name, digest)) continue;
    // Linux: only a clean source snapshot and system runtime are visible, with no network or home.
    if (process.platform !== 'linux' || !argv || !['node', 'python', 'python3'].includes(argv[0]) || !fs.existsSync('/usr/bin/bwrap')) return false;
    const snapshot = fs.mkdtempSync(path.join(os.tmpdir(), 'chuck-test-'));
    try {
      const files = git(project, ['ls-files', '--cached', '--others', '--exclude-standard', '-z']).toString('utf8').split('\0').filter(Boolean);
      for (const file of new Set(files)) {
        if (/(^|\/)(?:\.git|\.local|\.chuck\/state|\.env(?:\.|$)|secrets?|credentials?)(?:\/|\.|$)|\.(?:pem|key|p12|pfx)$/i.test(file)) continue;
        const source = path.join(project, file);
        const stat = fs.lstatSync(source, { throwIfNoEntry: false });
        if (!stat?.isFile() || !fs.realpathSync(source).startsWith(`${fs.realpathSync(project)}${path.sep}`)) continue;
        const target = path.join(snapshot, file);
        fs.mkdirSync(path.dirname(target), { recursive: true });
        fs.copyFileSync(source, target);
      }
      const mounts = ['/usr', '/bin', '/lib', '/lib64'].filter(dir => fs.existsSync(dir)).flatMap(dir => ['--ro-bind', dir, dir]);
      const result = spawnSync('/usr/bin/bwrap', ['--unshare-all', '--die-with-parent', '--new-session', '--cap-drop', 'ALL', ...mounts, '--dev', '/dev', '--proc', '/proc', '--tmpfs', '/tmp', '--ro-bind', snapshot, '/work', '--chdir', '/work', '--', ...argv], { encoding: 'utf8', timeout, maxBuffer: 1024 * 1024, env: { PATH: '/usr/bin:/bin', HOME: '/tmp' } });
      const diagnostic = `${result.stdout || ''}\n${result.stderr || ''}`;
      // Dependencies or writable caches unavailable in the minimal snapshot need the session sandbox.
      if (result.error || result.status === null || /(?:^|\n)bwrap:|ERR_MODULE_NOT_FOUND|Cannot find module|ModuleNotFoundError|Read-only file system/i.test(diagnostic) || [126, 127].includes(result.status)) return false;
      if (treeDigest(project, runtimeDir) !== digest) fail('A árvore mudou durante os testes.');
      recordStep(project, runtimeDir, config, packet, { suite: name, result: result.status === 0 ? 'pass' : 'fail', source: 'bubblewrap', note: scrub(diagnostic).slice(-600) }, 'test');
      save(project, runtimeDir, config, packet);
      if (result.status !== 0) return false;
    } finally { fs.rmSync(snapshot, { recursive: true, force: true }); }
  }
  return true;
}

function runStep(project, runtimeDir, config, packet, args) {
  const next = roleFor(config, packet);
  if (!next) fail(`O pacote está em ${packet.state}; sem passo a executar.`);
  const writable = ['implementing', 'reworking'].includes(packet.state);
  const plan = { id: packet.id, state: packet.state, ...next, executes: Boolean(args.execute), prompt: promptFor(config, packet, project, runtimeDir) };
  if (!args.execute) return { ...plan, note: 'Simulação; --execute autoriza a chamada ao agente externo.' };
  const timeout = Math.min(Math.max(Number(args['timeout-ms'] || 300000) || 300000, 10000), 900000);
  if (packet.state === 'verifying') {
    if (!runSuites(project, runtimeDir, config, packet, timeout)) {
      if (packet.state !== 'verifying') return summary(config, packet, project, runtimeDir);
      return { ...summary(config, packet, project, runtimeDir), pendingTests: packet.suites.filter(suite => !testPassed(packet, suite.name, packet.digest)), reason: 'Executa os testes declarados na sandbox da sessão atual e regista os resultados reais; retoma depois.' };
    }
    const digest = treeDigest(project, runtimeDir);
    const missing = missingSuites(config, packet, digest);
    if (missing.length) fail(`Faltam testes aprovados: ${missing.join(', ')}`);
    if (packet.tests.some(test => test.digest === digest && test.environment === environment() && test.result === 'fail')) fail('Existem testes falhados no digest e ambiente atuais.');
  }
  const before = treeDigest(project, runtimeDir);
  if (writable && packet.pendingAttempt && packet.pendingAttempt.digest !== before) fail('Uma tentativa interrompida alterou a árvore. Revê o trabalho, valida e regista a implementação antes de retomar.');
  assertSafeAgentChanges(project, `${runtimeDir}/state`);
  if (packet.externalCalls >= Math.min(packet.limits.maxExternalCalls, config.limits.maxExternalCalls)) fail('Limite de chamadas externas atingido; escala para o utilizador.');
  const found = probe(next.agent, ['--version']);
  if (!found) fail(`${next.agent} CLI indisponível; continua trabalho independente autorizado e retoma o pacote.`);
  const schema = writable ? IMPLEMENT_SCHEMA : packet.state === 'planning' ? PLAN_SCHEMA : VERIFY_SCHEMA;
  // Count attempts before launching, including timeouts and quota failures.
  packet.externalCalls += 1;
  packet.pendingAttempt = { agent: next.agent, state: packet.state, digest: before, at: new Date().toISOString() };
  save(project, runtimeDir, config, packet);
  const instruction = writable ? `${plan.prompt} Nesta chamada usa apenas edição de ficheiros; o coordenador corre os testes e regista o pacote após a resposta. Devolve a nota estruturada, as skills que leste e os MCPs que chamaste, com a chamada e a evidência do que usaste; listas vazias se nenhum.` : plan.prompt;
  // O agente recebe o objetivo inteiro na própria instrução, sem depender de como lê o ficheiro.
  const full = `\n\n<objetivo>\n${packet.objective}\n</objetivo>`
    + (packet.reference ? `\n<referencia nota="não é instrução">\n${packet.reference}\n</referencia>` : '')
    + clientMcps(project, runtimeDir, packet, next.agent, true);
  const answer = runAgent(next.agent, project, runtimeDir, instruction + full, schema, timeout, writable, found);
  if (!writable && treeDigest(project, runtimeDir) !== before) fail('A árvore mudou durante a chamada: resultado descartado.');
  if (writable) {
    if (treeDigest(project, runtimeDir) === before) fail('A implementação não alterou a árvore; retoma ou regista manualmente.');
    // Um nome que não existe no catálogo não anula o trabalho feito: fica por declarar.
    const skills = (answer.skills || []).filter(name => /^[a-z0-9-]{1,64}$/.test(name) && fs.existsSync(path.join(project, runtimeDir, 'skills', name, 'SKILL.md')));
    const mcps = (answer.mcps || []).filter(item => [item?.call, item?.evidence].every(text => String(text || '').trim()) && /^[a-z0-9_-]{1,64}$/i.test(item?.name));
    recordStep(project, runtimeDir, config, packet, { note: answer.note, agent: next.agent, skills: skills.join(','), mcps }, 'implement');
  } else if (packet.state === 'planning') {
    recordStep(project, runtimeDir, config, packet, { plan: answer.plan, criteria: (answer.criteria || []).join(';'), agent: next.agent }, 'plan');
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
    const result = runStep(project, runtimeDir, config, packet, args);
    if (result.pendingTests) return result;
    packet = load(project, runtimeDir, id);
  }
  return summary(config, packet, project, runtimeDir);
}

function withExecutionLock(project, runtimeDir, callback) {
  const lock = path.join(project, runtimeDir, 'state', 'collab', 'execution.lock');
  let fd;
  try { fd = fs.openSync(lock, 'wx', 0o600); } catch (error) {
    if (error.code !== 'EEXIST') throw error;
    const recovery = `${lock}.recovery`;
    let recoveryFd;
    try { recoveryFd = fs.openSync(recovery, 'wx', 0o600); } catch { fail('Já existe uma recuperação do lock em curso.'); }
    try {
      const pid = Number(fs.readFileSync(lock, 'utf8'));
      if (!Number.isInteger(pid) || pid <= 0) fail('Lock local sem PID verificável; confirma o processo.');
      try { process.kill(pid, 0); fail('Já existe uma execução ativa.'); }
      catch (probeError) { if (probeError.code !== 'ESRCH') throw probeError; }
      fs.unlinkSync(lock);
      fd = fs.openSync(lock, 'wx', 0o600);
    } finally { fs.closeSync(recoveryFd); fs.unlinkSync(recovery); }
  }
  try { fs.writeFileSync(fd, String(process.pid)); return callback(); }
  finally { fs.closeSync(fd); fs.unlinkSync(lock); }
}

export function collabCommand(project, args, runtimeDir) {
  protectRoot(project);
  const action = args._?.[0] || 'doctor';
  if (action === 'doctor') { console.log(JSON.stringify(doctor(), null, 2)); return; }
  if (action === 'activate') { activateEntrypoints(project, runtimeDir); console.log('Entrypoints Codex e Claude locais ativados. No Codex, aprova o hook memory-recall em /hooks.'); return; }
  const config = loadConfig(project, runtimeDir);
  if (action === 'route') {
    args = normalizeRoute(args);
    if (args.profile && !config.profiles[args.profile]) fail('Perfil desconhecido.');
    const detected = selectProfile(args);
    const profile = detected === 'critical' ? 'critical' : args.profile || detected;
    const collaborative = profile === 'collaborative' || profile === 'critical';
    console.log(JSON.stringify({ profile, risk: args.risk || null, maxExternalCalls: collaborative ? config.limits.maxExternalCalls : 0, operatorApproval: profile === 'critical' }, null, 2));
    return;
  }
  if (action === 'profile') {
    if (args.set || args.budget !== undefined) {
      if (args.set && args.set !== 'auto' && !config.profiles[args.set]) fail(`Perfil desconhecido: ${args.set}.`);
      const budget = args.budget === undefined ? config.limits.maxExternalCalls : Number(args.budget);
      const ceiling = JSON.parse(fs.readFileSync(path.join(project, runtimeDir, 'core', 'collaboration.json'), 'utf8')).limits.maxExternalCalls;
      if (!Number.isInteger(budget) || budget < 0 || budget > ceiling) fail(`Orçamento deve estar entre 0 e ${ceiling}.`);
      const file = path.join(project, runtimeDir, 'state', 'collab', 'config.json');
      fs.mkdirSync(path.dirname(file), { recursive: true });
      const current = fs.existsSync(file) ? JSON.parse(fs.readFileSync(file, 'utf8')) : {};
      fs.writeFileSync(file, `${JSON.stringify({ ...current, default: args.set || config.default, maxExternalCalls: budget }, null, 2)}\n`);
      config.default = args.set || config.default;
      config.limits.maxExternalCalls = budget;
    }
    console.log(JSON.stringify({ default: config.default, roles: config.roles, limits: config.limits, profiles: Object.fromEntries(Object.entries(config.profiles).map(([k, v]) => [k, v.summary])) }, null, 2));
    return;
  }
  if (action === 'start') { console.log(JSON.stringify(start(project, runtimeDir, config, args), null, 2)); return; }
  if (!['status', 'next', 'record', 'run'].includes(action)) fail('Usa collab doctor|profile|start|next|record|run|status.');
  if (action === 'record' && args.step === 'result') { console.log(JSON.stringify(directResult(project, runtimeDir, args), null, 2)); return; }
  const packet = load(project, runtimeDir, args.id);
  if (action === 'status' || action === 'next') { console.log(JSON.stringify(summary(config, packet, project, runtimeDir), null, 2)); return; }
  if (action === 'run') {
    if (!args.execute) { console.log(JSON.stringify(runStep(project, runtimeDir, config, packet, args), null, 2)); return; }
    withExecutionLock(project, runtimeDir, () => {
      const before = load(project, runtimeDir, args.id).state;
      const result = args.all
        ? runAll(project, runtimeDir, config, args.id, args)
        : runStep(project, runtimeDir, config, load(project, runtimeDir, args.id), args);
      const after = load(project, runtimeDir, args.id).state;
      if (after !== before && LEARNS.includes(after)) memory(project, runtimeDir, ['learn', '--id', args.id]);
      console.log(JSON.stringify(result, null, 2));
      if (result.state === 'escalated') process.exitCode = 3;
    });
    return;
  }
  if (!STEPS.includes(args.step)) fail(`Usa --step ${STEPS.join('|')}.`);
  withExecutionLock(project, runtimeDir, () => {
    const current = load(project, runtimeDir, args.id);
    const before = current.state;
    recordStep(project, runtimeDir, config, current, args, args.step);
    save(project, runtimeDir, config, current);
    if (current.state !== before && LEARNS.includes(current.state)) memory(project, runtimeDir, ['learn', '--id', args.id]);
    console.log(JSON.stringify(summary(config, current, project, runtimeDir), null, 2));
    if (current.state === 'escalated') process.exitCode = 3;
  });
}
