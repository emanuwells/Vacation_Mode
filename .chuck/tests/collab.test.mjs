import assert from 'node:assert/strict';
import fs from 'node:fs';
import os from 'node:os';
import path from 'node:path';
import test from 'node:test';
import { spawnSync } from 'node:child_process';
import { fileURLToPath } from 'node:url';

const root = fileURLToPath(new URL('../..', import.meta.url));
process.env.CHUCK_CODEX_BIN = path.join(os.tmpdir(), 'chuck-test-model-disabled');
process.env.CHUCK_CLAUDE_BIN = path.join(os.tmpdir(), 'chuck-test-model-disabled');
// Os testes nunca escrevem na memória partilhada do utilizador.
process.env.CHUCK_MEMORY_DIR = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-memory-suite-'));
process.on('exit', () => fs.rmSync(process.env.CHUCK_MEMORY_DIR, { recursive: true, force: true }));
const tool = path.join(root, '.chuck', 'tools', 'chuck-toolkit.mjs');

function git(project, ...args) {
  const result = spawnSync('git', args, { cwd: project, encoding: 'utf8' });
  assert.equal(result.status, 0, result.stderr);
}

function makeProject(t) {
  const project = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-collab-test-'));
  t.after(() => fs.rmSync(project, { recursive: true, force: true }));
  for (const relative of ['.chuck/core/collaboration.json', '.chuck/adapters/claude/settings.json', '.chuck/AGENTS.md', '.chuck/agent-entrypoint.md']) {
    const target = path.join(project, relative);
    fs.mkdirSync(path.dirname(target), { recursive: true });
    fs.copyFileSync(path.join(root, relative), target);
  }
  fs.writeFileSync(path.join(project, 'app.txt'), 'v0\n');
  fs.writeFileSync(path.join(project, '.gitignore'), 'fail-flag\n');
  git(project, 'init', '-q');
  git(project, 'config', 'user.email', 'teste@example.invalid');
  git(project, 'config', 'user.name', 'Teste');
  git(project, 'add', '-A');
  git(project, 'commit', '-q', '-m', 'base');
  return project;
}

function collab(project, args, env = {}) {
  const result = spawnSync(process.execPath, [tool, 'collab', '--project', project, ...args], { encoding: 'utf8', env: { ...process.env, ...env } });
  let json = null;
  try { json = JSON.parse(result.stdout); } catch { /* erro sem JSON */ }
  return { status: result.status, json, stderr: result.stderr, stdout: result.stdout };
}

const edit = (project, text) => fs.writeFileSync(path.join(project, 'app.txt'), text);
const findings = (project, list, name = 'findings.json') => {
  const file = path.join(project, '..', `${path.basename(project)}-${name}`);
  fs.writeFileSync(file, JSON.stringify({ summary: 'revisão', criteriaEvaluated: true, unmetCriteria: [], findings: list }));
  return file;
};
const bug = (message, severity = 'high') => ({ severity, file: 'app.txt', line: 1, message, recommendation: 'corrigir' });

test('direct não cria pacote nem consome chamadas externas', t => {
  const project = makeProject(t);
  const started = collab(project, ['start', '--id', 'D1', '--objective', 'x']);
  assert.equal(started.status, 0, started.stderr);
  assert.equal(started.json.profile, 'direct');
  assert.equal(started.json.packet, false);
  assert.equal(fs.existsSync(path.join(project, '.chuck', 'state', 'collab', 'D1.json')), false);
});

test('collaborative: plano, implementação, findings, retrabalho e fecho', t => {
  const project = makeProject(t);
  let r = collab(project, ['start', '--id', 'C1', '--objective', 'Corrigir o ficheiro', '--profile', 'collaborative']);
  assert.equal(r.json.state, 'planning');
  assert.equal(r.json.next.agent, 'codex');
  assert.ok(r.json.next.prompt.split(/\s+/).length <= 150);
  r = collab(project, ['record', '--id', 'C1', '--step', 'plan', '--plan', 'Mudar v0 para v1', '--criteria', 'v1 presente']);
  assert.equal(r.json.state, 'implementing');
  assert.equal(r.json.next.agent, 'claude');
  assert.equal(collab(project, ['record', '--id', 'C1', '--step', 'verify', '--file', 'x']).status, 1);
  edit(project, 'v1\n');
  r = collab(project, ['record', '--id', 'C1', '--step', 'implement']);
  assert.equal(r.json.state, 'verifying');
  r = collab(project, ['record', '--id', 'C1', '--step', 'verify', '--file', findings(project, [bug('Falta validar a entrada 10')])]);
  assert.equal(r.json.state, 'reworking');
  assert.equal(r.json.round, 1);
  assert.ok(r.json.next.prompt.split(/\s+/).length <= 150);
  edit(project, 'v2\n');
  assert.equal(collab(project, ['record', '--id', 'C1', '--step', 'implement']).json.state, 'verifying');
  r = collab(project, ['record', '--id', 'C1', '--step', 'verify', '--file', findings(project, [bug('Outro defeito')], 'b.json'), '--external']);
  assert.equal(r.json.state, 'reworking');
  edit(project, 'v3\n');
  collab(project, ['record', '--id', 'C1', '--step', 'implement']);
  r = collab(project, ['record', '--id', 'C1', '--step', 'verify', '--file', findings(project, [bug('Terceiro defeito')], 'third.json')]);
  assert.equal(r.json.state, 'escalated', 'duas correções, três verificações');
  assert.equal(r.status, 3);
});

test('um finding bloqueante repetido escala sem nova ronda e a árvore igual não se verifica duas vezes', t => {
  const project = makeProject(t);
  collab(project, ['profile', '--set', 'collaborative']);
  collab(project, ['start', '--id', 'R1', '--objective', 'x']);
  collab(project, ['record', '--id', 'R1', '--step', 'plan', '--plan', 'p']);
  edit(project, 'a\n');
  collab(project, ['record', '--id', 'R1', '--step', 'implement']);
  let r = collab(project, ['record', '--id', 'R1', '--step', 'verify', '--file', findings(project, [bug('Falta validar a entrada 10')])]);
  assert.equal(r.json.state, 'reworking');
  assert.match(collab(project, ['record', '--id', 'R1', '--step', 'implement']).stderr, /não mudou/);
  edit(project, 'b\n');
  collab(project, ['record', '--id', 'R1', '--step', 'implement']);
  const config = path.join(project, '.chuck', 'state', 'collab', 'config.json');
  fs.writeFileSync(config, JSON.stringify({ default: 'collaborative', maxRounds: 3 }));
  r = collab(project, ['record', '--id', 'R1', '--step', 'verify', '--file', findings(project, [bug('falta validar a entrada 99')], 'c.json')]);
  assert.equal(r.json.state, 'escalated');
  assert.match(r.json.reason, /repetido/);
  assert.match(collab(project, ['record', '--id', 'R1', '--step', 'verify', '--file', 'x']).stderr, /não aguarda verificação/);
});

test('findings baixos não bloqueiam e fecham o pedido', t => {
  const project = makeProject(t);
  collab(project, ['start', '--id', 'L1', '--objective', 'x', '--profile', 'collaborative']);
  collab(project, ['record', '--id', 'L1', '--step', 'plan', '--plan', 'p']);
  edit(project, 'ok\n');
  collab(project, ['record', '--id', 'L1', '--step', 'implement']);
  const r = collab(project, ['record', '--id', 'L1', '--step', 'verify', '--file', findings(project, [bug('Nome pouco claro', 'low')])]);
  assert.equal(r.json.state, 'done');
});

test('o verificador não pode ser o implementador', t => {
  const project = makeProject(t);
  collab(project, ['start', '--id', 'V1', '--objective', 'x', '--profile', 'collaborative']);
  collab(project, ['record', '--id', 'V1', '--step', 'plan', '--plan', 'p']);
  edit(project, 'ok\n');
  collab(project, ['record', '--id', 'V1', '--step', 'implement', '--agent', 'codex']);
  const r = collab(project, ['record', '--id', 'V1', '--step', 'verify', '--agent', 'codex', '--file', findings(project, [])]);
  assert.equal(r.status, 1);
  assert.match(r.stderr, /não pode ser o implementador/);
});

test('critical exige contrato, risco e testes aprovados no mesmo digest', t => {
  const project = makeProject(t);
  assert.match(collab(project, ['start', '--id', 'K1', '--objective', 'x', '--profile', 'critical', '--collaborate']).stderr, /exige --contract/);
  assert.match(collab(project, ['start', '--id', 'K1', '--objective', 'x', '--profile', 'critical', '--collaborate', '--contract', 'CHUCK-1']).stderr, /exige --risk/);
  collab(project, ['start', '--id', 'K1', '--objective', 'x', '--profile', 'critical', '--collaborate', '--contract', 'CHUCK-1', '--risk', 'high']);
  collab(project, ['record', '--id', 'K1', '--step', 'plan', '--plan', 'p']);
  edit(project, 'prod\n');
  collab(project, ['record', '--id', 'K1', '--step', 'implement']);
  const file = findings(project, [bug('Detalhe médio relevante', 'medium')]);
  assert.match(collab(project, ['record', '--id', 'K1', '--step', 'verify', '--file', file]).stderr, /security-gate/);
  assert.equal(collab(project, ['record', '--id', 'K1', '--step', 'test', '--suite', 'security-gate', '--result', 'pass']).status, 0);
  const r = collab(project, ['record', '--id', 'K1', '--step', 'verify', '--file', file]);
  assert.equal(r.status, 0, r.stderr);
  assert.equal(r.json.state, 'reworking', 'em critical, medium também bloqueia');
  edit(project, 'prod2\n');
  assert.match(collab(project, ['record', '--id', 'K1', '--step', 'implement']).stdout, /verifying/);
  assert.match(collab(project, ['record', '--id', 'K1', '--step', 'verify', '--file', file]).stderr, /Faltam testes aprovados neste digest/);
});

test('o pacote não conta como alteração da árvore', t => {
  const project = makeProject(t);
  const a = collab(project, ['start', '--id', 'P1', '--objective', 'x', '--profile', 'collaborative']);
  assert.equal(a.json.digestChanged, false);
  collab(project, ['record', '--id', 'P1', '--step', 'plan', '--plan', 'p']);
  assert.equal(collab(project, ['status', '--id', 'P1']).json.digestChanged, false);
});

test('run só chama o agente externo com --execute e respeita o limite de chamadas', t => {
  const project = makeProject(t);
  const fake = path.join(project, '..', `${path.basename(project)}-codex.mjs`);
  fs.writeFileSync(fake, `
import fs from 'node:fs';
const a = process.argv.slice(2);
if (a[0] === '--version') { console.log('codex-cli fake 1.0'); process.exit(0); }
if (a[0] === 'exec' && a.includes('--help')) { console.log('--sandbox --output-schema --ephemeral'); process.exit(0); }
fs.readFileSync(0, 'utf8');
const out = a[a.indexOf('--output-last-message') + 1];
const schema = JSON.parse(fs.readFileSync(a[a.indexOf('--output-schema') + 1], 'utf8'));
fs.writeFileSync(out, JSON.stringify(schema.required.includes('plan') ? { plan: 'Plano falso', criteria: ['c1', 'c2'] } : { summary: 'ok', criteriaEvaluated: true, unmetCriteria: [], findings: [] }));
`);
  t.after(() => fs.rmSync(fake, { force: true }));
  const env = { CHUCK_CODEX_BIN: fake };
  collab(project, ['start', '--id', 'E1', '--objective', 'x', '--profile', 'collaborative']);
  const dry = collab(project, ['run', '--id', 'E1'], env);
  assert.equal(dry.json.executes, false);
  assert.equal(collab(project, ['status', '--id', 'E1']).json.state, 'planning');
  const planned = collab(project, ['run', '--id', 'E1', '--execute'], env);
  assert.equal(planned.status, 0, planned.stderr);
  assert.equal(planned.json.state, 'implementing');
  assert.equal(planned.json.externalCalls, '1/7');
  edit(project, 'feito\n');
  collab(project, ['record', '--id', 'E1', '--step', 'implement']);
  const verified = collab(project, ['run', '--id', 'E1', '--execute'], env);
  assert.equal(verified.json.state, 'done');
  assert.equal(verified.json.externalCalls, '2/7');
});

test('o perfil do executor mantém todas as proteções do adaptador', { skip: !fs.existsSync(path.join(root, '.chuck/adapters/claude/settings.executor.json')) && 'executor privado excluído da distribuição genérica' }, () => {
  const read = name => JSON.parse(fs.readFileSync(path.join(root, '.chuck', 'adapters', 'claude', name), 'utf8'));
  const base = read('settings.json');
  const executor = read('settings.executor.json');
  for (const rule of base.permissions.deny) assert.ok(executor.permissions.deny.includes(rule), rule);
  assert.deepEqual(executor.hooks, base.hooks);
  assert.equal(executor.sandbox.enabled, true);
  assert.equal(executor.sandbox.failIfUnavailable, true);
});

// Agente simulado: o Codex planeia e verifica, o Claude escreve a tentativa seguinte.
function fakeAgents(t, project, attempts, reviews) {
  const base = path.join(project, '..', `${path.basename(project)}-`);
  const state = `${base}state.json`;
  const fake = `${base}agent.mjs`;
  fs.writeFileSync(state, JSON.stringify({ attempts, reviews, calls: [] }));
  fs.writeFileSync(fake, `
import fs from 'node:fs';
const a = process.argv.slice(2);
if (a[0] === '--version') { console.log('fake 1.0'); process.exit(0); }
if (a.includes('--help')) { console.log('ok'); process.exit(0); }
const state = JSON.parse(fs.readFileSync(${JSON.stringify(state)}, 'utf8'));
const save = () => fs.writeFileSync(${JSON.stringify(state)}, JSON.stringify(state));
const prompt = fs.readFileSync(0, 'utf8');
if (a[0] === 'exec') {
  const schema = JSON.parse(fs.readFileSync(a[a.indexOf('--output-schema') + 1], 'utf8'));
  const planning = schema.required.includes('plan');
  state.calls.push(planning ? 'plan' : 'verify');
  const answer = planning ? { plan: 'p', criteria: ['c'] } : { summary: 's', criteriaEvaluated: true, unmetCriteria: [], findings: state.reviews.shift() || [] };
  save();
  fs.writeFileSync(a[a.indexOf('--output-last-message') + 1], JSON.stringify(answer));
} else {
  state.calls.push('implement');
  state.args = a;
  state.prompt = prompt;
  fs.writeFileSync('app.txt', state.attempts.shift());
  save();
  console.log(JSON.stringify({ structured_output: { note: 'feito' } }));
}
`);
  t.after(() => { fs.rmSync(fake, { force: true }); fs.rmSync(state, { force: true }); });
  return { env: { CHUCK_CODEX_BIN: fake, CHUCK_CLAUDE_BIN: fake }, read: () => JSON.parse(fs.readFileSync(state, 'utf8')) };
}

const check = `check=node -e "process.exit(require('fs').readFileSync('app.txt','utf8').startsWith('ok')?0:1)"`;
const startAll = (project, id, extra = ['--test', check]) =>
  collab(project, ['start', '--id', id, '--objective', 'x', '--profile', 'collaborative', ...extra]);

// A sessão de teste executa apenas a fixture de dados criada neste ficheiro.
function runWithSessionTests(project, id, env) {
  const args = ['run', '--id', id, '--execute', '--all'];
  let result = collab(project, args, env);
  while (result.json?.pendingTests) {
    assert.equal(result.json.state, 'verifying');
    const pass = fs.readFileSync(path.join(project, 'app.txt'), 'utf8').startsWith('ok');
    const recorded = collab(project, ['record', '--id', id, '--step', 'test', '--suite', 'check', '--result', pass ? 'pass' : 'fail']);
    if (recorded.status === 3) return recorded;
    assert.equal(recorded.status, 0, recorded.stderr);
    result = collab(project, args, env);
  }
  return result;
}

test('--all: teste falhado e finding voltam ao implementador até done, numa invocação', t => {
  const project = makeProject(t);
  const fake = fakeAgents(t, project, ['mau\n', 'ok 1\n', 'ok 2\n'], [[bug('Falta um caso')], []]);
  assert.equal(startAll(project, 'ALL').status, 0);
  const r = runWithSessionTests(project, 'ALL', fake.env);
  assert.equal(r.status, 0, r.stderr);
  assert.equal(r.json.state, 'done');
  assert.deepEqual(fake.read().calls, ['plan', 'implement', 'implement', 'verify', 'implement', 'verify']);
  assert.ok(fake.read().args.includes('--settings'), 'o Claude arranca com as proteções');
});

test('--all: esgotadas as correções escala com saída 3', t => {
  const project = makeProject(t);
  const fake = fakeAgents(t, project, ['a\n', 'b\n', 'c\n'], []);
  startAll(project, 'ESC');
  const r = runWithSessionTests(project, 'ESC', fake.env);
  assert.equal(r.status, 3, r.stderr);
  assert.equal(r.json.state, 'escalated');
  assert.equal(r.json.externalCalls, '4/7', 'não verifica código com testes a falhar');
});

test('--all: falha de infraestrutura para, conta a chamada e retoma sem repetir', t => {
  const project = makeProject(t);
  const fake = fakeAgents(t, project, ['ok\n'], [[]]);
  startAll(project, 'RET');
  const broken = { ...fake.env, CHUCK_CLAUDE_BIN: path.join(project, 'nao-existe') };
  assert.equal(collab(project, ['run', '--id', 'RET', '--execute', '--all'], broken).status, 1);
  const r = runWithSessionTests(project, 'RET', fake.env);
  assert.equal(r.json.state, 'done', r.stderr);
  assert.deepEqual(fake.read().calls, ['plan', 'implement', 'verify']);
  assert.equal(r.json.externalCalls, '3/7');
});

test('--all exige testes declarados e recusa formato inválido', t => {
  const project = makeProject(t);
  startAll(project, 'SEM', []);
  assert.match(collab(project, ['run', '--id', 'SEM', '--execute', '--all']).stderr, /exige testes/);
  assert.match(startAll(project, 'MAL', ['--test', 'semcomando']).stderr, /nome=comando/);
});

test('doctor verifica as opções por --help, sem chamar modelos', t => {
  const project = makeProject(t);
  const fake = path.join(project, '..', `${path.basename(project)}-doctor.mjs`);
  fs.writeFileSync(fake, `
const a = process.argv.slice(2);
if (a[0] === '--version') console.log('fake 1.0');
else console.log('--sandbox --output-schema');
`);
  t.after(() => fs.rmSync(fake, { force: true }));
  const r = collab(project, ['doctor'], { CHUCK_CODEX_BIN: fake, CHUCK_CLAUDE_BIN: path.join(project, 'nao-existe') });
  assert.equal(r.status, 0, r.stderr);
  assert.equal(r.json.modelCalls, false);
  assert.equal(r.json.adapters.codex.installed, true);
  assert.equal(r.json.adapters.codex.automatic, false, 'falta --ephemeral');
  assert.equal(r.json.adapters.claude.installed, false);
  assert.equal(r.json.manual.available, true);
});

test('config de projeto não passa o teto de rondas nem aceita perfis ou agentes desconhecidos', t => {
  const project = makeProject(t);
  const config = path.join(project, '.chuck', 'state', 'collab', 'config.json');
  fs.mkdirSync(path.dirname(config), { recursive: true });
  for (const bad of [{ maxRounds: 9 }, { default: 'turbo' }, { roles: { verifier: 'gemini' } }]) {
    fs.writeFileSync(config, JSON.stringify(bad));
    assert.equal(collab(project, ['profile']).status, 1);
  }
});


test('critical exige sempre revisor distinto, mesmo num pedido simples ou sem orçamento', t => {
  const project = makeProject(t);
  const simple = ['start', '--id', 'P1', '--objective', 'x', '--intent', 'bugfix', '--complexity', 'simple', '--environment', 'production'];
  assert.match(collab(project, simple).stderr, /exige --contract/);
  assert.equal(collab(project, ['profile', '--budget', '0']).status, 0);
  const r = collab(project, [...simple, '--contract', 'CHUCK-1', '--risk', 'high']);
  assert.equal(r.status, 0, r.stderr);
  assert.equal(r.json.profile, 'critical');
  assert.equal(r.json.state, 'planning');
});

test('implementador simulado altera a fixture; falhas contam e permitem retoma', t => {
  const project = makeProject(t);
  const fake = path.join(project, '..', `${path.basename(project)}-claude.mjs`);
  fs.writeFileSync(fake, `import fs from 'node:fs';
if (process.argv.includes('--version')) { console.log('fake'); process.exit(0); }
if (fs.existsSync('fail-flag')) { console.error('authentication required'); process.exit(1); }
if (!process.argv.includes('--print')) process.exit(1);
fs.writeFileSync('app.txt', 'done\\n');
console.log(JSON.stringify({structured_output:{note:'feito'}}));`);
  t.after(() => fs.rmSync(fake, { force: true }));
  collab(project, ['start', '--id', 'AUTO', '--objective', 'x', '--profile', 'collaborative']);
  collab(project, ['record', '--id', 'AUTO', '--step', 'plan', '--plan', 'p']);
  const env = {CHUCK_CLAUDE_BIN:fake};
  fs.writeFileSync(path.join(project,'fail-flag'),'');
  assert.match(collab(project, ['run', '--id', 'AUTO', '--execute'], env).stderr, /autenticação/);
  assert.equal(collab(project, ['status', '--id', 'AUTO']).json.externalCalls, '1/7');
  fs.unlinkSync(path.join(project,'fail-flag'));
  const ended = spawnSync(process.execPath, ['-e', '']);
  fs.writeFileSync(path.join(project, '.chuck/state/collab/execution.lock'), String(ended.pid));
  const done = collab(project, ['run', '--id', 'AUTO', '--execute'], env);
  assert.equal(done.status, 0, done.stderr);
  assert.equal(done.json.state, 'verifying');
  assert.equal(done.json.externalCalls, '2/7');
  assert.equal(fs.readFileSync(path.join(project,'app.txt'),'utf8'), 'done\n');
});


test('routing considera risco operacional e complexidade separadamente', t => {
  const project = makeProject(t);
  for (const [intent, complexity, environment, expected] of [
    ['consultation', 'simple', 'local', 'direct'], ['diagnosis', 'complex', 'local', 'direct'],
    ['bugfix', 'simple', 'local', 'direct'], ['feature', 'complex', 'local', 'collaborative'],
    ['frontend', 'complex', 'local', 'collaborative'], ['database', 'simple', 'local', 'direct'],
    ['feature', 'medium', 'local', 'collaborative'], ['diagnosis', 'medium', 'local', 'direct'],
    ['bugfix', 'simple', 'production', 'critical'], ['deploy', 'simple', 'local', 'critical']]) {
    const r = collab(project, ['route', '--intent', intent, '--complexity', complexity, '--environment', environment]);
    assert.equal(r.json.profile, expected, r.stderr);
  }
  const risk = collab(project, ['route', '--intent', 'bugfix', '--environment', 'production', '--profile', 'direct']);
  assert.equal(risk.json.operatorApproval, true);
  assert.equal(risk.json.profile, 'critical');
  assert.equal(collab(project, ['profile', '--budget', '0']).status, 0);
  // Sem orçamento, a revisão não é dispensada: o perfil mantém-se e o pacote fica por verificar.
  const broke = collab(project, ['route', '--intent', 'feature', '--complexity', 'medium']).json;
  assert.deepEqual([broke.profile, broke.maxExternalCalls], ['collaborative', 0]);
  assert.equal(collab(project, ['start', '--id', 'SEM', '--objective', 'x', '--complexity', 'medium']).json.profile, 'collaborative');
  assert.equal(collab(project, ['profile', '--budget', '8']).status, 1);
});

test('erro material de severidade baixa bloqueia a conclusão', t => {
  const project = makeProject(t);
  collab(project, ['start', '--id', 'MAT', '--objective', 'x', '--complexity', 'complex']);
  collab(project, ['record', '--id', 'MAT', '--step', 'plan', '--plan', 'p']);
  edit(project, 'ok');
  collab(project, ['record', '--id', 'MAT', '--step', 'implement']);
  const r = collab(project, ['record', '--id', 'MAT', '--step', 'verify', '--file', findings(project, [{ ...bug('Requisito incumprido', 'low'), material: true }])]);
  assert.equal(r.json.state, 'reworking');
  edit(project, 'ok 2');
  collab(project, ['record', '--id', 'MAT', '--step', 'implement']);
  const review = findings(project, [], 'criteria.json');
  fs.writeFileSync(review, JSON.stringify({ summary: 'incompleto', criteriaEvaluated: true, unmetCriteria: ['Falta requisito'], findings: [] }));
  assert.equal(collab(project, ['record', '--id', 'MAT', '--step', 'verify', '--file', review]).json.state, 'reworking');
});

test('complexidade média reutiliza o plano, regista skills reais e exige revisão', t => {
  const project = makeProject(t);
  fs.mkdirSync(path.join(project, '.chuck/skills/safe-refactor'), { recursive: true });
  fs.writeFileSync(path.join(project, '.chuck/skills/safe-refactor/SKILL.md'), '---\nname: safe-refactor\n---\n');
  collab(project, ['start', '--id', 'MED', '--objective', 'x', '--complexity', 'medium']);
  assert.equal(collab(project, ['record', '--id', 'MED', '--step', 'plan', '--plan', 'plano existente']).json.externalCalls, '0/7');
  edit(project, 'ok');
  assert.match(collab(project, ['record', '--id', 'MED', '--step', 'implement', '--skills', 'inventada']).stderr, /Skill desconhecida/);
  const r = collab(project, ['record', '--id', 'MED', '--step', 'implement', '--skills', 'safe-refactor']);
  assert.equal(r.json.state, 'verifying', r.stderr);
  assert.match(r.json.next.prompt, /Skills e MCPs declarados/);
});

test('o pedido direto recebe o que o pacote anterior ensinou', t => {
  const project = makeProject(t);
  fs.cpSync(path.join(root, '.chuck', 'tools', 'graph'), path.join(project, '.chuck', 'tools', 'graph'),
    { recursive: true, filter: source => !source.includes('__pycache__') });
  const store = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-memory-test-'));
  t.after(() => fs.rmSync(store, { recursive: true, force: true }));
  const env = { CHUCK_MEMORY_DIR: store };
  git(project, 'add', '-A');
  git(project, 'commit', '-q', '-m', 'memória');
  collab(project, ['start', '--id', 'MEM', '--objective', 'Corrigir o cálculo do inventário', '--complexity', 'medium'], env);
  collab(project, ['record', '--id', 'MEM', '--step', 'plan', '--plan', 'p'], env);
  edit(project, 'v1\n');
  // Sem a chamada e a evidência, um MCP não se declara.
  assert.match(collab(project, ['record', '--id', 'MEM', '--step', 'implement', '--mcps', '[{"name":"playwright-mcp"}]'], env).stderr, /exige a chamada/);
  const mcps = JSON.stringify([{ name: 'playwright-mcp', call: 'browser_snapshot', evidence: 'captura do formulário' }]);
  collab(project, ['record', '--id', 'MEM', '--step', 'implement', '--mcps', mcps], env);
  const verdict = findings(project, [bug('O cálculo do inventário ignora o zero')]);
  fs.writeFileSync(verdict, JSON.stringify({ ...JSON.parse(fs.readFileSync(verdict, 'utf8')), appliedMcps: ['playwright-mcp', 'inventado'] }));
  const reviewed = collab(project, ['record', '--id', 'MEM', '--step', 'verify', '--file', verdict], env);
  assert.equal(reviewed.json.state, 'reworking', reviewed.stderr);
  const packet = JSON.parse(fs.readFileSync(path.join(project, '.chuck', 'state', 'collab', 'MEM.json'), 'utf8'));
  assert.deepEqual([packet.implemented[0].mcps[0].call, packet.rounds[0].applied], ['browser_snapshot', ['playwright-mcp']]);
  const direct = collab(project, ['start', '--id', 'D2', '--objective', 'rever o cálculo do inventário'], env);
  assert.equal(direct.json.packet, false);
  assert.match(direct.json.reference, /Erros anteriores a evitar, por confirmar: corrigir/);
  const routing = path.join(project, '.chuck', 'skills', 'routing.json');
  fs.mkdirSync(path.join(path.dirname(routing), 'bugfix-diagnostics'), { recursive: true });
  fs.writeFileSync(path.join(path.dirname(routing), 'bugfix-diagnostics', 'SKILL.md'), '# skill de teste\n');
  fs.writeFileSync(routing, JSON.stringify({ maxSkills: 2, rules: [{ id: 'r', words: ['inventario'], skills: ['bugfix-diagnostics'] }] }));
  const off = collab(project, ['start', '--id', 'D3', '--objective', 'rever o cálculo do inventário'], { ...env, CHUCK_MEMORY: 'off' });
  assert.match(off.json.reference, /Skills a ler: bugfix-diagnostics/);
  assert.doesNotMatch(off.json.reference, /Erros anteriores/);
  const long = collab(project, ['start', '--id', 'D6', '--objective', 'rever o cálculo do inventário', '--complexity', 'medium', '--reference', 'contexto '.repeat(200)], env);
  assert.match(long.json.reference, /Skills a ler: bugfix-diagnostics/);
  assert.ok(long.json.reference.length <= 1000);
  // O objetivo em ficheiro também consulta, e o desfecho de um pedido direto fica registado sem pacote.
  const file = path.join(store, 'pedido.txt');
  fs.writeFileSync(file, 'rever o cálculo do inventário');
  assert.match(collab(project, ['start', '--id', 'D4', '--objective-file', file], env).json.reference, /Erros anteriores/);
  const result = ['record', '--id', 'D4', '--step', 'result', '--result', 'fail', '--objective', 'exportar o relatório mensal'];
  assert.match(collab(project, result, env).stderr, /--evidence/);
  assert.match(collab(project, [...result, '--evidence', 'teste test_export'], env).stderr, /--cause/);
  assert.match(collab(project, [...result.map(item => item === 'fail' ? 'pass' : item), '--evidence', 'x'], env).stderr, /--fix/);
  result.push('--cause', 'o relatório mensal perde a última linha', '--prevention', 'comparar o total de linhas');
  assert.ok(collab(project, [...result, '--evidence', 'teste test_export'], env).json.recorded);
  assert.match(collab(project, ['start', '--id', 'D5', '--objective', 'exportar o relatório mensal'], env).json.reference, /comparar o total de linhas/);
});

test('a memória de um projeto não passa a outro; só o genérico, sem origem nem evidência', t => {
  const [first, second] = [makeProject(t), makeProject(t)];
  const store = fs.mkdtempSync(path.join(os.tmpdir(), 'wells-memory-test-'));
  t.after(() => fs.rmSync(store, { recursive: true, force: true }));
  const cli = path.join(root, '.chuck', 'tools', 'graph', 'cli.py');
  const python = process.env.CHUCK_GRAPH_PYTHON || (process.platform === 'win32' ? 'python' : 'python3');
  const memory = (project, args, input) => spawnSync(python, ['-B', cli, '--project', project, ...args],
    { input, encoding: 'utf8', env: { ...process.env, CHUCK_MEMORY_DIR: store, PYTHONIOENCODING: 'utf-8' } });
  const record = fields => memory(first, ['record', '--file', '-'], JSON.stringify({ domain: 'geral', outcome: 'failure', action: 'exportar relatório',
    situation: 'o relatório exportado perde linhas', prevention: 'comparar o total', evidence: ['teste privado'], ...fields }));
  assert.equal(record({}).status, 0);
  for (const situation of ['o relatório em /Users/ana/cliente perde linhas', 'o relatório de srv-contas.intra perde linhas']) {
    assert.notEqual(record({ scope: 'generic', situation }).status, 0, situation);
  }
  const recalled = () => JSON.parse(memory(second, ['recall', 'relatório exportado perde linhas']).stdout).use;
  assert.deepEqual(recalled(), []);
  assert.equal(record({ scope: 'generic', action: 'exportar em blocos' }).status, 0);
  const shared = recalled();
  assert.equal(shared.length, 1);
  assert.ok(!('evidence' in shared[0]) && !('project' in shared[0]));
});

test('ativação Claude local preserva deny e hooks', t => {
  const project = makeProject(t);
  const directory = path.join(project, '.claude');
  fs.mkdirSync(directory);
  const target = path.join(directory, 'settings.json');
  fs.writeFileSync(target, JSON.stringify({ permissions: { deny: ['Bash(custom *)'] } }));
  assert.equal(collab(project, ['activate']).status, 0);
  const loaded = JSON.parse(fs.readFileSync(target, 'utf8'));
  assert.ok(loaded.permissions.deny.includes('Bash(custom *)'));
  assert.ok(loaded.permissions.deny.includes('Edit(/.chuck/**)'));
  assert.ok(loaded.hooks.SessionStart.length);
  assert.match(fs.readFileSync(path.join(project, 'AGENTS.md'), 'utf8'), /\.chuck\/AGENTS.md/);
});

test('ativação regista o memory-recall no Claude e no Codex sem perder o que já havia', t => {
  const project = makeProject(t);
  const handler = path.join(project, '.chuck', 'extensions', 'hooks', 'memory-recall', 'handler.mjs');
  fs.mkdirSync(path.dirname(handler), { recursive: true });
  fs.copyFileSync(path.join(root, '.chuck', 'extensions', 'hooks', 'memory-recall', 'handler.mjs'), handler);
  fs.mkdirSync(path.join(project, '.codex'));
  const codex = path.join(project, '.codex', 'hooks.json');
  fs.writeFileSync(codex, JSON.stringify({ hooks: { UserPromptSubmit: [{ hooks: [{ type: 'command', command: 'meu-hook' }, { type: 'command', command: 'node "C:/old/.chuck/extensions/hooks/memory-recall/handler.mjs" --client codex' }, { type: 'command', command: 'node tools/custom-memory-recall/handler.mjs' }, { type: 'command', command: `node --import ./monitor.mjs "${handler.replaceAll('\\', '/')}" --client codex` }] }] } }));
  assert.equal(collab(project, ['activate']).status, 0);
  assert.equal(collab(project, ['activate']).status, 0);
  const registered = JSON.parse(fs.readFileSync(codex, 'utf8')).hooks.UserPromptSubmit;
  assert.deepEqual(registered.map(entry => entry.hooks[0].command.includes('memory-recall') ? 'memory' : entry.hooks[0].command), ['meu-hook', 'memory']);
  assert.match(registered[1].hooks[0].command, /--client codex$/);
  assert.ok(!JSON.stringify(registered).includes('C:/old/'));
  assert.ok(JSON.stringify(registered).includes('tools/custom-memory-recall'));
  assert.ok(JSON.stringify(registered).includes('--import ./monitor.mjs'));
  const claude = JSON.parse(fs.readFileSync(path.join(project, '.claude', 'settings.json'), 'utf8'));
  assert.equal(JSON.stringify(claude.hooks.UserPromptSubmit).split('memory-recall/handler.mjs').length, 2);
  assert.match(fs.readFileSync(path.join(project, '.gitignore'), 'utf8'), /\/\.codex\/hooks\.json/);
});

test('o hook do Codex não se escreve se o Git não o ignorar', t => {
  const project = makeProject(t);
  const handler = path.join(project, '.chuck', 'extensions', 'hooks', 'memory-recall', 'handler.mjs');
  fs.mkdirSync(path.dirname(handler), { recursive: true });
  fs.copyFileSync(path.join(root, '.chuck', 'extensions', 'hooks', 'memory-recall', 'handler.mjs'), handler);
  fs.appendFileSync(path.join(project, '.gitignore'), '\n/.codex/hooks.json\n!/.codex/hooks.json\n');
  assert.equal(collab(project, ['activate']).status, 0);
  assert.ok(!fs.existsSync(path.join(project, '.codex', 'hooks.json')));
});

test('um hooks.json do Codex versionado fica como está', t => {
  const project = makeProject(t);
  const handler = path.join(project, '.chuck', 'extensions', 'hooks', 'memory-recall', 'handler.mjs');
  fs.mkdirSync(path.dirname(handler), { recursive: true });
  fs.copyFileSync(path.join(root, '.chuck', 'extensions', 'hooks', 'memory-recall', 'handler.mjs'), handler);
  fs.mkdirSync(path.join(project, '.codex'));
  const codex = path.join(project, '.codex', 'hooks.json');
  fs.writeFileSync(codex, '{}\n');
  assert.equal(spawnSync('git', ['add', '-f', '.codex/hooks.json'], { cwd: project }).status, 0);
  assert.equal(collab(project, ['activate']).status, 0);
  assert.equal(fs.readFileSync(codex, 'utf8'), '{}\n');
});
